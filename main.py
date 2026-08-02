
from __future__ import annotations

import asyncio
import ast
import base64
import csv
import math
import hashlib
import hmac
import io
import json
import os
import re
import secrets
import shutil
import sqlite3
import time
import threading
import tempfile
import unicodedata
import zipfile
import uuid
from contextlib import asynccontextmanager
from datetime import datetime, timedelta, timezone
from difflib import SequenceMatcher
from decimal import Decimal, InvalidOperation, getcontext
from pathlib import Path
from typing import Any, Callable
from urllib.parse import urlparse
from xml.sax.saxutils import escape as xml_escape

import httpx
import jwt
from bs4 import BeautifulSoup
from docx import Document
from fastapi import BackgroundTasks, Cookie, Depends, FastAPI, File, Form, Header, HTTPException, Request, Response, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, JSONResponse, PlainTextResponse, StreamingResponse
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from pydantic import BaseModel, EmailStr, Field
from pypdf import PdfReader

from barsan_location import (
    NeshanServiceError,
    extract_location_query,
    format_location_answer,
    is_location_request,
    lookup_neshan,
    normalize_location_text,
)
from barsan_math_templates import parse_math_template_definition, solve_from_templates

try:
    from barsan_core.fastpath import LruTtlCache
    from barsan_core.math_engine import (
        calculate_from_question as core_calculate_from_question,
        format_decimal as core_format_decimal,
        normalize_expression as core_normalize_expression,
        safe_calculate as core_safe_calculate,
    )
    from barsan_core.providers import build_provider_request, parse_provider_response
    from barsan_core.training import parse_training_locally
except ModuleNotFoundError:  # Flat GitHub/Railway deployment
    from barsan_core_flat import (
        LruTtlCache,
        build_provider_request,
        calculate_from_question as core_calculate_from_question,
        format_decimal as core_format_decimal,
        normalize_expression as core_normalize_expression,
        parse_provider_response,
        parse_training_locally,
        safe_calculate as core_safe_calculate,
    )

try:
    import fitz  # PyMuPDF: page rendering and embedded-image detection for PDF vision indexing
except ImportError:  # pragma: no cover - validated at runtime when PDF vision is enabled
    fitz = None

_CONFIG_WARNINGS: list[str] = []


def _env_text(name: str, default: str) -> str:
    raw = os.getenv(name)
    if raw is None or not raw.strip():
        return default
    return raw.strip()


def _env_int(name: str, default: int) -> int:
    raw = os.getenv(name)
    if raw is None or not raw.strip():
        return default
    try:
        return int(raw.strip())
    except ValueError:
        _CONFIG_WARNINGS.append(f"{name} عدد صحیح نیست؛ مقدار پیش‌فرض {default} استفاده شد.")
        return default


def _env_float(name: str, default: float) -> float:
    raw = os.getenv(name)
    if raw is None or not raw.strip():
        return default
    try:
        return float(raw.strip())
    except ValueError:
        _CONFIG_WARNINGS.append(f"{name} عدد معتبر نیست؛ مقدار پیش‌فرض {default} استفاده شد.")
        return default


def _env_bool(name: str, default: bool) -> bool:
    raw = os.getenv(name)
    if raw is None or not raw.strip():
        return default
    normalized = raw.strip().lower()
    if normalized in {"1", "true", "yes", "on"}:
        return True
    if normalized in {"0", "false", "no", "off"}:
        return False
    _CONFIG_WARNINGS.append(f"{name} بولی معتبر نیست؛ مقدار پیش‌فرض استفاده شد.")
    return default


def _env_json_text(name: str, default: Any, expected: type | tuple[type, ...]) -> str:
    raw = os.getenv(name)
    if raw is None or not raw.strip():
        return json.dumps(default, ensure_ascii=False)
    try:
        parsed = json.loads(raw)
        if not isinstance(parsed, expected):
            raise ValueError
        return raw.strip()
    except (json.JSONDecodeError, ValueError):
        _CONFIG_WARNINGS.append(f"{name} JSON معتبر نیست؛ مقدار امن پیش‌فرض استفاده شد.")
        return json.dumps(default, ensure_ascii=False)


def _coerce_int(value: Any, default: int) -> int:
    try:
        return int(value)
    except (TypeError, ValueError, OverflowError):
        return default


def _coerce_float(value: Any, default: float = 0.0) -> float:
    try:
        return float(value)
    except (TypeError, ValueError, OverflowError):
        return default


APP_NAME = _env_text("APP_NAME", "Barsan AI Chatbot")
ENVIRONMENT = _env_text("ENVIRONMENT", "production").lower()
PORT = max(1, min(65535, _env_int("PORT", 8080)))
PUBLIC_BASE_URL = _env_text("PUBLIC_BASE_URL", "https://chat-6-production.up.railway.app").rstrip("/")
DATABASE_URL = _env_text("DATABASE_URL", "sqlite:////data/barsan.db")
UPLOAD_DIR = Path(_env_text("UPLOAD_DIR", "/data/uploads"))
UPLOAD_SESSION_DIR = Path(_env_text("UPLOAD_SESSION_DIR", "/data/upload-sessions"))
MAX_UPLOAD_MB = max(1, _env_int("MAX_UPLOAD_MB", 500))
UPLOAD_CHUNK_MB = max(1, min(16, _env_int("UPLOAD_CHUNK_MB", 8)))
UPLOAD_CHUNK_BYTES = UPLOAD_CHUNK_MB * 1024 * 1024
UPLOAD_SESSION_TTL_HOURS = max(1, min(168, _env_int("UPLOAD_SESSION_TTL_HOURS", 24)))
GOOGLE_DOC_MAX_MB = max(1, min(MAX_UPLOAD_MB, _env_int("GOOGLE_DOC_MAX_MB", 100)))
DOCUMENT_SUFFIXES = {'.pdf','.docx','.xlsx','.csv','.txt','.json','.html','.htm','.md'}
JWT_SECRET = _env_text("JWT_SECRET", "")
JWT_EXPIRE_MINUTES = max(5, _env_int("JWT_EXPIRE_MINUTES", 720))
COOKIE_SECURE = _env_bool("COOKIE_SECURE", True)
INITIAL_ADMIN_USERNAME = _env_text("INITIAL_ADMIN_USERNAME", "admin")
INITIAL_ADMIN_EMAIL = _env_text("INITIAL_ADMIN_EMAIL", "admin@barsanai.com")
INITIAL_ADMIN_PASSWORD = os.getenv("INITIAL_ADMIN_PASSWORD", "")
INITIAL_ADMIN_NAME = _env_text("INITIAL_ADMIN_NAME", "مدیر بارسان")
MASTER_ADMIN_USERNAME = _env_text("MASTER_ADMIN_USERNAME", INITIAL_ADMIN_USERNAME)
MASTER_ADMIN_EMAIL = _env_text("MASTER_ADMIN_EMAIL", INITIAL_ADMIN_EMAIL)
ADMIN_PASSWORD_RESET_ON_STARTUP = _env_bool("ADMIN_PASSWORD_RESET_ON_STARTUP", False)

# Neshan address intelligence. The key is injected only through Railway Variables.
LOCATION_ROUTING_ENABLED = _env_bool("LOCATION_ROUTING_ENABLED", True)
NESHAN_API_KEY = os.getenv("NESHAN_API_KEY", "").strip()
NESHAN_GEOCODING_URL = _env_text("NESHAN_GEOCODING_URL", "https://api.neshan.org/geocoding/v1").rstrip("/")
NESHAN_SEARCH_URL = _env_text("NESHAN_SEARCH_URL", "https://api.neshan.org/v3/search").rstrip("/")
NESHAN_GEOCODING_PLUS = _env_bool("NESHAN_GEOCODING_PLUS", True)
NESHAN_SEARCH_ENRICHMENT = _env_bool("NESHAN_SEARCH_ENRICHMENT", True)
NESHAN_AI_QUERY_REWRITE_ENABLED = _env_bool("NESHAN_AI_QUERY_REWRITE_ENABLED", True)
NESHAN_MIN_CONFIDENCE = min(0.99, max(0.3, _env_float("NESHAN_MIN_CONFIDENCE", 0.68)))
NESHAN_TIMEOUT_SECONDS = min(30.0, max(3.0, _env_float("NESHAN_TIMEOUT_SECONDS", 10.0)))
NESHAN_MAX_RESULTS = min(10, max(1, _env_int("NESHAN_MAX_RESULTS", 5)))
NESHAN_CACHE_TTL_DAYS = min(365, max(1, _env_int("NESHAN_CACHE_TTL_DAYS", 30)))
NESHAN_CACHE_MAX_ROWS = max(100, _env_int("NESHAN_CACHE_MAX_ROWS", 10000))
NESHAN_HOT_CACHE_MAX_ROWS = max(100, _env_int("NESHAN_HOT_CACHE_MAX_ROWS", 3000))
NESHAN_HOT_CACHE_TTL_SECONDS = max(30, _env_int("NESHAN_HOT_CACHE_TTL_SECONDS", 3600))
AI_PROVIDER = _env_text("AI_PROVIDER", "openai_compatible").lower()

# Generic OpenAI-compatible provider. Switch API vendors later by changing only
# AI_API_KEY, AI_BASE_URL and AI_MODEL in Railway Variables.
AI_API_KEY = os.getenv("AI_API_KEY", "") or os.getenv("GAPGPT_API_KEY", "") or os.getenv("OPENAI_API_KEY", "")
AI_BASE_URL = os.getenv("AI_BASE_URL", "https://api.gapgpt.app/v1").rstrip("/")
AI_MODEL = os.getenv("AI_MODEL", "gpt-4o-mini").strip()
AI_PROVIDER_LABEL = os.getenv("AI_PROVIDER_LABEL", "GapGPT").strip() or "AI provider"
AI_CHAT_COMPLETIONS_PATH = os.getenv("AI_CHAT_COMPLETIONS_PATH", "/chat/completions").strip() or "/chat/completions"
AI_TIMEOUT_SECONDS = max(5.0, _env_float("AI_TIMEOUT_SECONDS", 180.0))
AI_MAX_RETRIES = max(0, _env_int("AI_MAX_RETRIES", 3))
AI_MAX_COMPLETION_TOKENS = max(256, _env_int("AI_MAX_COMPLETION_TOKENS", 2400))
AI_DEFAULT_MAX_COMPLETION_TOKENS = max(128, min(AI_MAX_COMPLETION_TOKENS, _env_int("AI_DEFAULT_MAX_COMPLETION_TOKENS", 450)))
AI_DETAILED_MAX_COMPLETION_TOKENS = max(AI_DEFAULT_MAX_COMPLETION_TOKENS, min(AI_MAX_COMPLETION_TOKENS, _env_int("AI_DETAILED_MAX_COMPLETION_TOKENS", 2400)))
AI_DEFAULT_MAX_ANSWER_CHARS = max(220, _env_int("AI_DEFAULT_MAX_ANSWER_CHARS", 700))
AI_DETAILED_MAX_ANSWER_CHARS = max(1200, _env_int("AI_DETAILED_MAX_ANSWER_CHARS", 12000))
AI_TEMPERATURE = min(1.0, max(0.0, _env_float("AI_TEMPERATURE", 0.12)))
AI_TOKEN_PARAMETER = os.getenv("AI_TOKEN_PARAMETER", "auto").strip().lower()
AI_SEND_TEMPERATURE = _env_bool("AI_SEND_TEMPERATURE", True)
AI_AUTH_HEADER = os.getenv("AI_AUTH_HEADER", "Authorization").strip() or "Authorization"
AI_AUTH_SCHEME = os.getenv("AI_AUTH_SCHEME", "Bearer").strip()
AI_EXTRA_HEADERS_JSON = _env_json_text("AI_EXTRA_HEADERS_JSON", {}, dict)
AI_PROVIDERS_JSON = _env_json_text("AI_PROVIDERS_JSON", [], (list, dict))
AI_CONTINUATION_ROUNDS = max(0, min(3, _env_int("AI_CONTINUATION_ROUNDS", 1)))
AI_ENFORCE_DETAILED_ANSWER = _env_bool("AI_ENFORCE_DETAILED_ANSWER", False)
AI_MIN_RESPONSE_CHARS = max(60, _env_int("AI_MIN_RESPONSE_CHARS", 120))
DIRECT_TRAINING_ANSWER_ENABLED = _env_bool("DIRECT_TRAINING_ANSWER_ENABLED", True)
ANSWER_CACHE_ENABLED = _env_bool("ANSWER_CACHE_ENABLED", True)
ANSWER_CACHE_FUZZY_THRESHOLD = min(1.0, max(0.90, _env_float("ANSWER_CACHE_FUZZY_THRESHOLD", 0.97)))
ANSWER_CACHE_MAX_AGE_DAYS = max(1, _env_int("ANSWER_CACHE_MAX_AGE_DAYS", 90))
ANSWER_CACHE_MAX_ROWS = max(100, _env_int("ANSWER_CACHE_MAX_ROWS", 5000))
ANSWER_CACHE_FUZZY_CANDIDATES = max(20, min(500, _env_int("ANSWER_CACHE_FUZZY_CANDIDATES", 120)))
ANSWER_CACHE_NAMESPACE = os.getenv("ANSWER_CACHE_NAMESPACE", "barsan-r20").strip() or "barsan-r20"

# Four-slot OpenAI-compatible API pool. Slot 1 falls back to the legacy generic
# variables, so old Railway deployments keep working without an immediate edit.
AI_API_KEY_1 = os.getenv("AI_API_KEY_1", "").strip()
AI_API_KEY_2 = os.getenv("AI_API_KEY_2", "").strip()
AI_API_KEY_3 = os.getenv("AI_API_KEY_3", "").strip()
AI_API_KEY_4 = os.getenv("AI_API_KEY_4", "").strip()
AI_BASE_URL_1 = os.getenv("AI_BASE_URL_1", "").strip().rstrip("/")
AI_BASE_URL_2 = os.getenv("AI_BASE_URL_2", "").strip().rstrip("/")
AI_BASE_URL_3 = os.getenv("AI_BASE_URL_3", "").strip().rstrip("/")
AI_BASE_URL_4 = os.getenv("AI_BASE_URL_4", "").strip().rstrip("/")
AI_MODEL_1 = os.getenv("AI_MODEL_1", "").strip()
AI_MODEL_2 = os.getenv("AI_MODEL_2", "").strip()
AI_MODEL_3 = os.getenv("AI_MODEL_3", "").strip()
AI_MODEL_4 = os.getenv("AI_MODEL_4", "").strip()
AI_PROVIDER_LABEL_1 = os.getenv("AI_PROVIDER_LABEL_1", "").strip()
AI_PROVIDER_LABEL_2 = os.getenv("AI_PROVIDER_LABEL_2", "").strip()
AI_PROVIDER_LABEL_3 = os.getenv("AI_PROVIDER_LABEL_3", "").strip()
AI_PROVIDER_LABEL_4 = os.getenv("AI_PROVIDER_LABEL_4", "").strip()
AI_KEY_RATE_LIMIT_COOLDOWN_SECONDS = max(30, _env_int("AI_KEY_RATE_LIMIT_COOLDOWN_SECONDS", 1800))
AI_KEY_QUOTA_COOLDOWN_SECONDS = max(300, _env_int("AI_KEY_QUOTA_COOLDOWN_SECONDS", 86400))
AI_KEY_TRANSIENT_COOLDOWN_SECONDS = max(15, _env_int("AI_KEY_TRANSIENT_COOLDOWN_SECONDS", 120))
AI_ROTATE_ON_TRANSIENT_ERRORS = _env_bool("AI_ROTATE_ON_TRANSIENT_ERRORS", True)

# Five-path model routing. FAQ/cache and direct training are zero-token routes;
# economy, standard and advanced routes select a model per API slot.
MODEL_ROUTING_ENABLED = _env_bool("MODEL_ROUTING_ENABLED", True)
MODEL_ROUTE_SIMPLE_MAX_WORDS = max(3, _env_int("MODEL_ROUTE_SIMPLE_MAX_WORDS", 24))
MODEL_ROUTE_MULTI_SOURCE_THRESHOLD = max(2, _env_int("MODEL_ROUTE_MULTI_SOURCE_THRESHOLD", 3))
MODEL_ROUTE_COMPLEX_KEYWORDS = tuple(x.strip() for x in os.getenv("MODEL_ROUTE_COMPLEX_KEYWORDS", "مقایسه,تحلیل,مرحله به مرحله,جزئیات,کامل,دقیق,علت,سناریو,استثنا").split(',') if x.strip())

# Estimated provider credit/cost. These values are configured by the owner because
# OpenAI-compatible vendors do not expose one common balance endpoint.
AI_INPUT_COST_PER_1M = [_env_float(f"AI_INPUT_COST_PER_1M_{i}", 0.0) for i in range(1,5)]
AI_OUTPUT_COST_PER_1M = [_env_float(f"AI_OUTPUT_COST_PER_1M_{i}", 0.0) for i in range(1,5)]
AI_CREDIT_AMOUNT = [_env_float(f"AI_CREDIT_AMOUNT_{i}", 0.0) for i in range(1,5)]
AI_CREDIT_CURRENCY = [os.getenv(f"AI_CREDIT_CURRENCY_{i}", "IRR").strip() or "IRR" for i in range(1,5)]

# Persistent abuse protection and account quotas.
REQUESTS_PER_MINUTE = max(1, _env_int("REQUESTS_PER_MINUTE", 30))
GUEST_REQUESTS_PER_MINUTE = max(1, _env_int("GUEST_REQUESTS_PER_MINUTE", REQUESTS_PER_MINUTE))
GUEST_DAILY_LIMIT = max(0, _env_int("GUEST_DAILY_LIMIT", 100))
GUEST_MONTHLY_LIMIT = max(0, _env_int("GUEST_MONTHLY_LIMIT", 1000))
INTEGRATION_DAILY_LIMIT = max(0, _env_int("INTEGRATION_DAILY_LIMIT", 5000))
RATE_LIMIT_RETENTION_DAYS = max(2, _env_int("RATE_LIMIT_RETENTION_DAYS", 45))
SQLITE_CACHE_KB = max(8000, min(131072, _env_int("SQLITE_CACHE_KB", 64000)))
SQLITE_MMAP_MB = max(0, min(512, _env_int("SQLITE_MMAP_MB", 128)))

# Approved cache has no time expiry and is invalidated only by knowledge/access changes.
# Self-analysis is kept in a separate temporary cache for at most 24 hours.
TEMPORARY_CACHE_HOURS = max(1, min(168, _env_int("TEMPORARY_CACHE_HOURS", 24)))
APPROVED_CACHE_MAX_ROWS = max(100, _env_int("APPROVED_CACHE_MAX_ROWS", 10000))
TEMPORARY_CACHE_MAX_ROWS = max(50, _env_int("TEMPORARY_CACHE_MAX_ROWS", 2000))
HOT_CACHE_MAX_ROWS = max(100, _env_int("HOT_CACHE_MAX_ROWS", 5000))
HOT_CACHE_TTL_SECONDS = max(10, _env_int("HOT_CACHE_TTL_SECONDS", 900))
FAQ_HOT_CACHE_MAX_ROWS = max(100, _env_int("FAQ_HOT_CACHE_MAX_ROWS", 10000))
TRAINING_LOCAL_PARSER_ONLY = _env_bool("TRAINING_LOCAL_PARSER_ONLY", True)

# Local hybrid semantic index. It adds zero-token semantic fingerprints to FTS/BM25.
SEMANTIC_SEARCH_ENABLED = _env_bool("SEMANTIC_SEARCH_ENABLED", True)
SEMANTIC_BUCKET_LIMIT = max(8, min(64, _env_int("SEMANTIC_BUCKET_LIMIT", 28)))
SEMANTIC_CANDIDATE_LIMIT = max(100, _env_int("SEMANTIC_CANDIDATE_LIMIT", 800))
RETRIEVAL_HIGH_CONFIDENCE = min(1.5, max(0.1, _env_float("RETRIEVAL_HIGH_CONFIDENCE", 0.62)))
RETRIEVAL_MEDIUM_CONFIDENCE = min(RETRIEVAL_HIGH_CONFIDENCE, max(0.05, _env_float("RETRIEVAL_MEDIUM_CONFIDENCE", 0.30)))

# Controlled conversational memory; used only for follow-up wording.
CONVERSATION_MEMORY_ENABLED = _env_bool("CONVERSATION_MEMORY_ENABLED", True)
CONVERSATION_MEMORY_MESSAGES = max(0, min(8, _env_int("CONVERSATION_MEMORY_MESSAGES", 4)))
CONVERSATION_MEMORY_MAX_CHARS = max(300, min(4000, _env_int("CONVERSATION_MEMORY_MAX_CHARS", 1400)))

# Health monitoring and backup limits.
HEALTH_MONITOR_ENABLED = _env_bool("HEALTH_MONITOR_ENABLED", True)
HEALTH_MONITOR_INTERVAL_SECONDS = max(60, _env_int("HEALTH_MONITOR_INTERVAL_SECONDS", 300))
HEALTH_DISK_WARNING_PERCENT = min(99, max(50, _env_int("HEALTH_DISK_WARNING_PERCENT", 85)))
HEALTH_ERROR_RATE_WARNING_PERCENT = min(100, max(1, _env_int("HEALTH_ERROR_RATE_WARNING_PERCENT", 25)))
BACKUP_MAX_MB = max(20, _env_int("BACKUP_MAX_MB", 500))
BACKUP_DIR = Path(_env_text("BACKUP_DIR", "/data/backups"))
AUTO_BACKUP_ENABLED = _env_bool("AUTO_BACKUP_ENABLED", True)
AUTO_BACKUP_INTERVAL_HOURS = max(1, _env_int("AUTO_BACKUP_INTERVAL_HOURS", 24))
AUTO_BACKUP_RETENTION = max(1, min(30, _env_int("AUTO_BACKUP_RETENTION", 7)))
BACKUP_OVERDUE_WARNING_HOURS = max(AUTO_BACKUP_INTERVAL_HOURS, _env_int("BACKUP_OVERDUE_WARNING_HOURS", 36))
BACKGROUND_DOCUMENT_PROCESSING = _env_bool("BACKGROUND_DOCUMENT_PROCESSING", True)
SQLITE_SINGLE_REPLICA_MODE = _env_bool("SQLITE_SINGLE_REPLICA_MODE", True)

# FAQ matching is always local and consumes zero model tokens.
FAQ_FUZZY_THRESHOLD = min(0.99, max(0.65, _env_float("FAQ_FUZZY_THRESHOLD", 0.84)))
FAQ_MAX_ROWS = max(100, _env_int("FAQ_MAX_ROWS", 5000))
TRAINING_STAGE_MIN_SCORE = min(1.5, max(0.05, _env_float("TRAINING_STAGE_MIN_SCORE", 0.28)))
SELF_ANALYSIS_ENABLED = _env_bool("SELF_ANALYSIS_ENABLED", True)

# Direct Gemini compatibility remains supported. The primary path is the OpenAI-compatible API pool.
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "")
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-2.5-flash")
GEMINI_TIMEOUT_SECONDS = max(5.0, _env_float("GEMINI_TIMEOUT_SECONDS", 120.0))
GEMINI_MAX_RETRIES = max(0, _env_int("GEMINI_MAX_RETRIES", 3))
PUBLIC_REGISTRATION_ENABLED = _env_bool("PUBLIC_REGISTRATION_ENABLED", False)
GUEST_CHAT_ENABLED = _env_bool("GUEST_CHAT_ENABLED", True)
RETRIEVAL_TOP_K = max(1, _env_int("RETRIEVAL_TOP_K", 12))
RETRIEVAL_TOTAL_ITEMS = max(RETRIEVAL_TOP_K, _env_int("RETRIEVAL_TOTAL_ITEMS", 16))
RETRIEVAL_MIN_SCORE = _env_float("RETRIEVAL_MIN_SCORE", 0.08)
RETRIEVAL_NEIGHBOR_CHUNKS = max(0, min(4, _env_int("RETRIEVAL_NEIGHBOR_CHUNKS", 2)))
RETRIEVAL_MAX_CONTEXT_CHARS = max(8000, _env_int("RETRIEVAL_MAX_CONTEXT_CHARS", 30000))
RETRIEVAL_SCAN_LIMIT = max(1000, _env_int("RETRIEVAL_SCAN_LIMIT", 8000))
RETRIEVAL_CHUNK_SIZE = max(900, _env_int("RETRIEVAL_CHUNK_SIZE", 1700))
RETRIEVAL_CHUNK_OVERLAP = max(120, min(RETRIEVAL_CHUNK_SIZE // 2, _env_int("RETRIEVAL_CHUNK_OVERLAP", 320)))
MIN_EXTRACTED_TEXT_CHARS = max(10, _env_int("MIN_EXTRACTED_TEXT_CHARS", 40))

# PDF visual indexing. Pages containing images (or too little extractable text) are
# rendered and sent to a vision-capable API slot once during indexing. The extracted
# text is then stored beside the normal PDF text and used by the same local RAG index.
PDF_VISION_ENABLED = _env_bool("PDF_VISION_ENABLED", True)
PDF_VISION_MAX_PAGES = max(1, min(500, _env_int("PDF_VISION_MAX_PAGES", 200)))
PDF_VISION_DPI = max(96, min(240, _env_int("PDF_VISION_DPI", 150)))
PDF_VISION_MIN_TEXT_CHARS = max(0, _env_int("PDF_VISION_MIN_TEXT_CHARS", 100))
PDF_VISION_MAX_RENDER_MB = max(1, _env_int("PDF_VISION_MAX_RENDER_MB", 5))
PDF_VISION_MAX_TOKENS = max(500, _env_int("PDF_VISION_MAX_TOKENS", 1800))
SOURCE_FIRST_STRICT = _env_bool("SOURCE_FIRST_STRICT", True)
SOURCE_ANSWER_VERIFICATION = _env_bool("SOURCE_ANSWER_VERIFICATION", True)
SOURCE_VERIFICATION_MAX_TOKENS = max(250, _env_int("SOURCE_VERIFICATION_MAX_TOKENS", 700))

# Voice-to-text for FAQ and training. Browser speech recognition is used first;
# uploaded audio can fall back to any API slot that has a transcription model.
TRANSCRIPTION_MAX_MB = max(1, min(50, _env_int("TRANSCRIPTION_MAX_MB", 20)))
AI_TRANSCRIPTION_MODEL_1 = os.getenv("AI_TRANSCRIPTION_MODEL_1", "").strip()
AI_TRANSCRIPTION_MODEL_2 = os.getenv("AI_TRANSCRIPTION_MODEL_2", "").strip()
AI_TRANSCRIPTION_MODEL_3 = os.getenv("AI_TRANSCRIPTION_MODEL_3", "").strip()
AI_TRANSCRIPTION_MODEL_4 = os.getenv("AI_TRANSCRIPTION_MODEL_4", "").strip()
AI_VISION_MODEL_1 = os.getenv("AI_VISION_MODEL_1", "").strip()
AI_VISION_MODEL_2 = os.getenv("AI_VISION_MODEL_2", "").strip()
AI_VISION_MODEL_3 = os.getenv("AI_VISION_MODEL_3", "").strip()
AI_VISION_MODEL_4 = os.getenv("AI_VISION_MODEL_4", "").strip()
ALLOWED_ORIGINS = [x.strip().rstrip("/") for x in os.getenv("ALLOWED_ORIGINS", PUBLIC_BASE_URL).split(",") if x.strip()]
INTEGRATION_API_KEYS_RAW = os.getenv("INTEGRATION_API_KEYS", "{}")
LOGIN_MAX_ATTEMPTS = max(1, _env_int("LOGIN_MAX_ATTEMPTS", 5))
LOGIN_LOCK_MINUTES = max(1, _env_int("LOGIN_LOCK_MINUTES", 15))
LOGIN_WINDOW_MINUTES = max(1, _env_int("LOGIN_WINDOW_MINUTES", 15))
LOCAL_TIMEZONE_OFFSET_MINUTES = _env_int("LOCAL_TIMEZONE_OFFSET_MINUTES", 210)
EXPORT_ROW_LIMIT = max(100, _env_int("EXPORT_ROW_LIMIT", 100000))
MAX_ARCHIVE_EXPANDED_MB = max(1, _env_int("MAX_ARCHIVE_EXPANDED_MB", 100))
MAX_PDF_PAGES = max(1, _env_int("MAX_PDF_PAGES", 500))

# Compatibility-only memory bucket. Enforcement is persisted in SQLite; clearing this
# object must not reset limits (covered by the release test).
RATE_BUCKETS: dict[str, list[float]] = {}
_HTTP_CLIENT: httpx.AsyncClient | None = None
_HEALTH_TASK: asyncio.Task[Any] | None = None
_BACKUP_LOCK = threading.RLock()
_UPLOAD_SESSION_LOCKS: dict[str,threading.Lock] = {}
_HOT_ANSWER_CACHE: LruTtlCache[tuple[str, int, str, str], dict[str, Any]] = LruTtlCache(
    HOT_CACHE_MAX_ROWS, HOT_CACHE_TTL_SECONDS
)
_FAQ_RESULT_CACHE: LruTtlCache[tuple[str, str, str], dict[str, Any] | bool] = LruTtlCache(
    FAQ_HOT_CACHE_MAX_ROWS, HOT_CACHE_TTL_SECONDS
)
_LOCATION_RESULT_CACHE: LruTtlCache[str, dict[str, Any]] = LruTtlCache(
    NESHAN_HOT_CACHE_MAX_ROWS, NESHAN_HOT_CACHE_TTL_SECONDS
)


def now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


def db_path() -> Path:
    if not DATABASE_URL.startswith("sqlite:///"):
        raise RuntimeError("این نسخه فقط SQLite را پشتیبانی می‌کند.")
    return Path(DATABASE_URL.removeprefix("sqlite:///"))

DB_PATH = db_path()


OPENAI_COMPATIBLE_PROVIDERS = {"openai_compatible", "gapgpt", "openai", "custom"}


def _slot_model_variants(slot: int, fallback: str) -> dict[str, str]:
    return {
        'economy': os.getenv(f'AI_MODEL_ECONOMY_{slot}', fallback).strip() or fallback,
        'standard': os.getenv(f'AI_MODEL_STANDARD_{slot}', fallback).strip() or fallback,
        'advanced': os.getenv(f'AI_MODEL_ADVANCED_{slot}', fallback).strip() or fallback,
    }


def configured_ai_slots() -> list[dict[str, Any]]:
    keys = [AI_API_KEY_1 or AI_API_KEY, AI_API_KEY_2, AI_API_KEY_3, AI_API_KEY_4]
    bases = [AI_BASE_URL_1 or AI_BASE_URL, AI_BASE_URL_2 or AI_BASE_URL, AI_BASE_URL_3 or AI_BASE_URL, AI_BASE_URL_4 or AI_BASE_URL]
    models = [AI_MODEL_1 or AI_MODEL, AI_MODEL_2 or AI_MODEL, AI_MODEL_3 or AI_MODEL, AI_MODEL_4 or AI_MODEL]
    labels = [AI_PROVIDER_LABEL_1 or AI_PROVIDER_LABEL, AI_PROVIDER_LABEL_2 or AI_PROVIDER_LABEL, AI_PROVIDER_LABEL_3 or AI_PROVIDER_LABEL, AI_PROVIDER_LABEL_4 or AI_PROVIDER_LABEL]
    slots: list[dict[str, Any]] = []
    for index, key in enumerate(keys, 1):
        if not key:
            continue
        base_model = models[index-1]
        protocol=os.getenv(f"AI_PROTOCOL_{index}", "openai").strip().lower() or "openai"
        default_path="" if protocol in {"anthropic","gemini"} else AI_CHAT_COMPLETIONS_PATH
        slots.append({
            "slot": index, "api_key": key, "base_url": bases[index-1].rstrip('/'),
            "model": base_model, "models": _slot_model_variants(index, base_model),
            "label": labels[index-1] or f"API {index}",
            "protocol": protocol,
            "chat_path": os.getenv(f"AI_CHAT_PATH_{index}", default_path).strip(),
            "token_parameter": os.getenv(f"AI_TOKEN_PARAMETER_{index}", AI_TOKEN_PARAMETER).strip().lower() or AI_TOKEN_PARAMETER,
            "auth_header": os.getenv(f"AI_AUTH_HEADER_{index}", AI_AUTH_HEADER).strip() or AI_AUTH_HEADER,
            "auth_scheme": os.getenv(f"AI_AUTH_SCHEME_{index}", AI_AUTH_SCHEME).strip(),
            "extra_headers": os.getenv(f"AI_EXTRA_HEADERS_JSON_{index}", AI_EXTRA_HEADERS_JSON).strip() or "{}",
            "response_text_path": os.getenv(f"AI_RESPONSE_TEXT_PATH_{index}", "").strip(),
            "prompt_tokens_path": os.getenv(f"AI_PROMPT_TOKENS_PATH_{index}", "").strip(),
            "output_tokens_path": os.getenv(f"AI_OUTPUT_TOKENS_PATH_{index}", "").strip(),
            "total_tokens_path": os.getenv(f"AI_TOTAL_TOKENS_PATH_{index}", "").strip(),
            "finish_reason_path": os.getenv(f"AI_FINISH_REASON_PATH_{index}", "").strip(),
            "input_cost_per_1m": AI_INPUT_COST_PER_1M[index-1],
            "output_cost_per_1m": AI_OUTPUT_COST_PER_1M[index-1],
            "credit_amount": AI_CREDIT_AMOUNT[index-1],
            "credit_currency": AI_CREDIT_CURRENCY[index-1],
        })
    try:
        custom_slots = json.loads(AI_PROVIDERS_JSON)
    except json.JSONDecodeError:
        custom_slots = []
    if isinstance(custom_slots, dict):
        custom_slots = custom_slots.get("providers") or custom_slots.get("slots") or []
    if isinstance(custom_slots, list):
        next_slot = max([int(item["slot"]) for item in slots] or [0]) + 1
        for raw in custom_slots[:20]:
            if not isinstance(raw, dict) or not str(raw.get("api_key") or "").strip():
                continue
            model = str(raw.get("model") or "").strip()
            base_url = str(raw.get("base_url") or "").strip().rstrip("/")
            if not model or not base_url:
                continue
            slot_number = _coerce_int(raw.get("slot"), next_slot)
            next_slot = max(next_slot, slot_number + 1)
            variants = raw.get("models") if isinstance(raw.get("models"), dict) else {}
            protocol=str(raw.get("protocol") or "openai").strip().lower()
            default_path="" if protocol in {"anthropic","gemini"} else AI_CHAT_COMPLETIONS_PATH
            slots.append({
                "slot": slot_number,
                "api_key": str(raw["api_key"]).strip(),
                "base_url": base_url,
                "model": model,
                "models": {name: str(variants.get(name) or model) for name in ("economy", "standard", "advanced")},
                "label": str(raw.get("label") or f"API {slot_number}"),
                "protocol": protocol,
                "chat_path": str(raw.get("chat_path") if raw.get("chat_path") is not None else default_path),
                "token_parameter": str(raw.get("token_parameter") or "auto"),
                "auth_header": str(raw.get("auth_header") or "Authorization"),
                "auth_scheme": str(raw.get("auth_scheme") if raw.get("auth_scheme") is not None else "Bearer"),
                "extra_headers": json.dumps(raw.get("extra_headers") or {}, ensure_ascii=False),
                "response_text_path": str(raw.get("response_text_path") or ""),
                "prompt_tokens_path": str(raw.get("prompt_tokens_path") or ""),
                "output_tokens_path": str(raw.get("output_tokens_path") or ""),
                "total_tokens_path": str(raw.get("total_tokens_path") or ""),
                "finish_reason_path": str(raw.get("finish_reason_path") or ""),
                "input_cost_per_1m": _coerce_float(raw.get("input_cost_per_1m")),
                "output_cost_per_1m": _coerce_float(raw.get("output_cost_per_1m")),
                "credit_amount": _coerce_float(raw.get("credit_amount")),
                "credit_currency": str(raw.get("credit_currency") or "IRR"),
            })
    slots.sort(key=lambda item: int(item["slot"]))
    return slots


def active_model_name() -> str:
    if AI_PROVIDER in OPENAI_COMPATIBLE_PROVIDERS:
        slots = configured_ai_slots()
        if not slots:
            return AI_MODEL
        try:
            active = _active_api_slot_number() if '_active_api_slot_number' in globals() else 1
            return next((item["model"] for item in slots if int(item["slot"]) == active), slots[0]["model"])
        except Exception:
            return slots[0]["model"]
    if AI_PROVIDER == "gemini":
        return GEMINI_MODEL
    return "local-fallback"


def active_max_completion_tokens(detailed: bool = False) -> int:
    requested = AI_DETAILED_MAX_COMPLETION_TOKENS if detailed else AI_DEFAULT_MAX_COMPLETION_TOKENS
    if AI_PROVIDER in OPENAI_COMPATIBLE_PROVIDERS:
        return min(AI_MAX_COMPLETION_TOKENS, requested)
    return requested


def active_temperature() -> float:
    if AI_PROVIDER in OPENAI_COMPATIBLE_PROVIDERS:
        return AI_TEMPERATURE
    return AI_TEMPERATURE


def validate_environment() -> None:
    allowed = OPENAI_COMPATIBLE_PROVIDERS | {"gemini", "local"}
    if AI_PROVIDER not in allowed:
        raise RuntimeError("AI_PROVIDER باید openai_compatible، gapgpt، gemini یا local باشد.")
    if AI_TOKEN_PARAMETER not in {"auto", "max_tokens", "max_completion_tokens"}:
        raise RuntimeError("AI_TOKEN_PARAMETER باید auto، max_tokens یا max_completion_tokens باشد.")
    try:
        extra_headers = json.loads(AI_EXTRA_HEADERS_JSON)
        if not isinstance(extra_headers, dict):
            raise ValueError
    except (json.JSONDecodeError, ValueError) as exc:
        raise RuntimeError("AI_EXTRA_HEADERS_JSON باید یک شیء JSON معتبر باشد.") from exc
    try:
        provider_config = json.loads(AI_PROVIDERS_JSON)
        if not isinstance(provider_config, (list, dict)):
            raise ValueError
    except (json.JSONDecodeError, ValueError) as exc:
        raise RuntimeError("AI_PROVIDERS_JSON باید آرایه یا شیء JSON معتبر باشد.") from exc
    if ENVIRONMENT == "production":
        if len(JWT_SECRET) < 32:
            raise RuntimeError("JWT_SECRET باید حداقل 32 کاراکتر باشد.")
        if len(INITIAL_ADMIN_PASSWORD) < 12:
            raise RuntimeError("INITIAL_ADMIN_PASSWORD باید حداقل 12 کاراکتر باشد.")
        if AI_PROVIDER in OPENAI_COMPATIBLE_PROVIDERS:
            slots = configured_ai_slots()
            if not slots:
                raise RuntimeError("حداقل یکی از AI_API_KEY_1 تا AI_API_KEY_4 یا AI_API_KEY الزامی است.")
            for slot in slots:
                if not slot["base_url"].startswith(("https://", "http://")):
                    raise RuntimeError(f"AI_BASE_URL اسلات {slot['slot']} معتبر نیست.")
                if not slot["model"]:
                    raise RuntimeError(f"AI_MODEL اسلات {slot['slot']} الزامی است.")
                if slot.get("protocol") not in {"openai", "openai_compatible", "azure", "anthropic", "gemini", "generic"}:
                    raise RuntimeError(f"AI_PROTOCOL اسلات {slot['slot']} پشتیبانی نمی‌شود.")
        if AI_PROVIDER == "gemini" and not GEMINI_API_KEY:
            raise RuntimeError("GEMINI_API_KEY برای AI_PROVIDER=gemini الزامی است.")


def get_db() -> sqlite3.Connection:
    con = sqlite3.connect(DB_PATH, timeout=30, check_same_thread=False)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys = ON")
    con.execute("PRAGMA journal_mode = WAL")
    con.execute("PRAGMA synchronous = NORMAL")
    con.execute("PRAGMA busy_timeout = 30000")
    con.execute("PRAGMA wal_autocheckpoint = 1000")
    con.execute("PRAGMA temp_store = MEMORY")
    con.execute(f"PRAGMA cache_size = -{SQLITE_CACHE_KB}")
    con.execute(f"PRAGMA mmap_size = {SQLITE_MMAP_MB * 1024 * 1024}")
    return con


def init_storage() -> None:
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    UPLOAD_SESSION_DIR.mkdir(parents=True, exist_ok=True)
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)


def column_names(db: sqlite3.Connection, table: str) -> set[str]:
    return {row[1] for row in db.execute(f"PRAGMA table_info({table})").fetchall()}


def _ensure_base_schema() -> None:
    with get_db() as db:
        db.executescript(
            """
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT UNIQUE,
                email TEXT UNIQUE,
                name TEXT NOT NULL,
                password_hash TEXT NOT NULL,
                salt TEXT NOT NULL,
                role TEXT NOT NULL DEFAULT 'user' CHECK(role IN ('user','manager','admin')),
                is_active INTEGER NOT NULL DEFAULT 1,
                created_by INTEGER,
                created_at TEXT NOT NULL,
                FOREIGN KEY(created_by) REFERENCES users(id)
            );

            CREATE TABLE IF NOT EXISTS documents (
                id TEXT PRIMARY KEY,
                filename TEXT NOT NULL,
                stored_path TEXT NOT NULL,
                mime_type TEXT,
                visibility TEXT NOT NULL DEFAULT 'public' CHECK(visibility IN ('public','authenticated','internal')),
                status TEXT NOT NULL DEFAULT 'ready',
                character_count INTEGER NOT NULL DEFAULT 0,
                chunk_count INTEGER NOT NULL DEFAULT 0,
                version INTEGER NOT NULL DEFAULT 1,
                created_by INTEGER,
                created_at TEXT NOT NULL,
                FOREIGN KEY(created_by) REFERENCES users(id)
            );

            CREATE TABLE IF NOT EXISTS chunks (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                document_id TEXT NOT NULL,
                chunk_index INTEGER NOT NULL,
                content TEXT NOT NULL,
                FOREIGN KEY(document_id) REFERENCES documents(id) ON DELETE CASCADE,
                UNIQUE(document_id, chunk_index)
            );

            CREATE VIRTUAL TABLE IF NOT EXISTS chunks_fts USING fts5(
                content,
                file_name,
                visibility,
                document_id UNINDEXED,
                chunk_index UNINDEXED,
                tokenize = 'unicode61'
            );

            CREATE TABLE IF NOT EXISTS conversations (
                id TEXT PRIMARY KEY,
                user_id INTEGER,
                external_user_id TEXT,
                title TEXT NOT NULL,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                FOREIGN KEY(user_id) REFERENCES users(id)
            );

            CREATE TABLE IF NOT EXISTS messages (
                id TEXT PRIMARY KEY,
                conversation_id TEXT NOT NULL,
                role TEXT NOT NULL CHECK(role IN ('user','assistant')),
                content TEXT NOT NULL,
                sources_json TEXT NOT NULL DEFAULT '[]',
                model TEXT,
                response_ms INTEGER,
                status TEXT NOT NULL DEFAULT 'answered',
                created_at TEXT NOT NULL,
                FOREIGN KEY(conversation_id) REFERENCES conversations(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS audit_logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER,
                action TEXT NOT NULL,
                details TEXT NOT NULL DEFAULT '{}',
                created_at TEXT NOT NULL,
                FOREIGN KEY(user_id) REFERENCES users(id)
            );

            CREATE INDEX IF NOT EXISTS idx_messages_conversation ON messages(conversation_id);
            CREATE INDEX IF NOT EXISTS idx_conversations_user ON conversations(user_id);
            CREATE INDEX IF NOT EXISTS idx_documents_created_at ON documents(created_at DESC);
            CREATE INDEX IF NOT EXISTS idx_users_username ON users(username);
            CREATE INDEX IF NOT EXISTS idx_users_email ON users(email);
            """
        )

        cols = column_names(db, 'users')
        if 'username' not in cols:
            db.execute("ALTER TABLE users ADD COLUMN username TEXT")
        if 'is_active' not in cols:
            db.execute("ALTER TABLE users ADD COLUMN is_active INTEGER NOT NULL DEFAULT 1")
        if 'created_by' not in cols:
            db.execute("ALTER TABLE users ADD COLUMN created_by INTEGER")
        if 'question_limit' not in cols:
            db.execute("ALTER TABLE users ADD COLUMN question_limit INTEGER")
        if 'questions_used' not in cols:
            db.execute("ALTER TABLE users ADD COLUMN questions_used INTEGER NOT NULL DEFAULT 0")

        dcols = column_names(db, 'documents')
        if 'status' not in dcols:
            db.execute("ALTER TABLE documents ADD COLUMN status TEXT NOT NULL DEFAULT 'ready'")
        if 'chunk_count' not in dcols:
            db.execute("ALTER TABLE documents ADD COLUMN chunk_count INTEGER NOT NULL DEFAULT 0")
        if 'version' not in dcols:
            db.execute("ALTER TABLE documents ADD COLUMN version INTEGER NOT NULL DEFAULT 1")

        mcols = column_names(db, 'messages')
        if 'response_ms' not in mcols:
            db.execute("ALTER TABLE messages ADD COLUMN response_ms INTEGER")
        if 'status' not in mcols:
            db.execute("ALTER TABLE messages ADD COLUMN status TEXT NOT NULL DEFAULT 'answered'")

        db.execute("UPDATE users SET username = lower(substr(email,1,instr(email,'@')-1)) WHERE (username IS NULL OR username = '') AND email LIKE '%@%'")
        backfill_fts(db)


def backfill_fts(db: sqlite3.Connection) -> None:
    current = db.execute("SELECT COUNT(*) FROM chunks_fts").fetchone()[0]
    source = db.execute("SELECT COUNT(*) FROM chunks").fetchone()[0]
    if current == source:
        return
    db.execute("DELETE FROM chunks_fts")
    rows = db.execute(
        """
        SELECT c.document_id, c.chunk_index, c.content, d.filename, d.visibility
        FROM chunks c JOIN documents d ON d.id = c.document_id
        ORDER BY c.id ASC
        """
    ).fetchall()
    db.executemany(
        "INSERT INTO chunks_fts(content, file_name, visibility, document_id, chunk_index) VALUES (?, ?, ?, ?, ?)",
        [(row['content'], row['filename'], row['visibility'], row['document_id'], row['chunk_index']) for row in rows],
    )


def hash_password(password: str, salt_hex: str | None = None) -> tuple[str, str]:
    salt = bytes.fromhex(salt_hex) if salt_hex else secrets.token_bytes(16)
    digest = hashlib.pbkdf2_hmac('sha256', password.encode(), salt, 250_000)
    return digest.hex(), salt.hex()


def verify_password(password: str, expected: str, salt_hex: str) -> bool:
    actual, _ = hash_password(password, salt_hex)
    return hmac.compare_digest(actual, expected)


def seed_admin() -> None:
    with get_db() as db:
        row = db.execute(
            """SELECT id FROM users
               WHERE is_owner=1 OR lower(username)=lower(?) OR lower(email)=lower(?)
               ORDER BY is_owner DESC, CASE WHEN lower(email)=lower(?) THEN 0 ELSE 1 END, id
               LIMIT 1""",
            (MASTER_ADMIN_USERNAME, MASTER_ADMIN_EMAIL, MASTER_ADMIN_EMAIL),
        ).fetchone()
        if row:
            db.execute("UPDATE users SET is_owner=0 WHERE is_owner=1 AND id != ?", (row['id'],))
            conflict = db.execute(
                "SELECT id FROM users WHERE id!=? AND (lower(username)=lower(?) OR lower(email)=lower(?)) LIMIT 1",
                (row['id'], MASTER_ADMIN_USERNAME, MASTER_ADMIN_EMAIL),
            ).fetchone()
            if conflict:
                db.execute("UPDATE users SET role='admin', is_active=1, is_owner=1 WHERE id=?", (row['id'],))
                _CONFIG_WARNINGS.append("نام کاربری یا ایمیل مالک با حساب دیگری تداخل دارد؛ مشخصات فعلی مالک حفظ شد.")
            else:
                db.execute(
                    "UPDATE users SET username=?, email=?, role='admin', is_active=1, is_owner=1 WHERE id=?",
                    (MASTER_ADMIN_USERNAME, MASTER_ADMIN_EMAIL, row['id']),
                )
            if ADMIN_PASSWORD_RESET_ON_STARTUP:
                password_hash, salt = hash_password(INITIAL_ADMIN_PASSWORD)
                db.execute("UPDATE users SET password_hash=?, salt=? WHERE id=?", (password_hash, salt, row['id']))
                db.execute(
                    "DELETE FROM login_attempts WHERE lower(identifier) IN (lower(?),lower(?))",
                    (MASTER_ADMIN_USERNAME, MASTER_ADMIN_EMAIL),
                )
            return
        password_hash, salt = hash_password(INITIAL_ADMIN_PASSWORD)
        db.execute(
            """
            INSERT INTO users(username,email,name,password_hash,salt,role,is_active,is_owner,created_at)
            VALUES (?,?,?,?,?,'admin',1,1,?)
            """,
            (MASTER_ADMIN_USERNAME, MASTER_ADMIN_EMAIL, INITIAL_ADMIN_NAME, password_hash, salt, now_iso()),
        )


def create_token(user_id: int, role: str) -> str:
    exp = datetime.now(timezone.utc) + timedelta(minutes=JWT_EXPIRE_MINUTES)
    return jwt.encode({'sub': str(user_id), 'role': role, 'exp': exp}, JWT_SECRET, algorithm='HS256')


def decode_token(token: str) -> dict[str, Any]:
    try:
        return jwt.decode(token, JWT_SECRET, algorithms=['HS256'])
    except jwt.PyJWTError as exc:
        raise HTTPException(status_code=401, detail='توکن نامعتبر یا منقضی است.') from exc


def current_user_optional(
    authorization: str | None = Header(default=None),
    barsan_token: str | None = Cookie(default=None),
) -> dict[str, Any] | None:
    token = barsan_token
    if authorization and authorization.lower().startswith('bearer '):
        token = authorization.split(' ', 1)[1].strip()
    if not token:
        return None
    payload = decode_token(token)
    with get_db() as db:
        row = db.execute(
            "SELECT id,username,email,name,role,is_active,is_owner,department,question_limit,questions_used,daily_question_limit,daily_questions_used,daily_quota_date,monthly_question_limit,monthly_questions_used,monthly_quota_month,created_at,last_login_at FROM users WHERE id=?",
            (int(payload['sub']),),
        ).fetchone()
    if not row or not row['is_active']:
        raise HTTPException(status_code=401, detail='حساب کاربری غیرفعال یا نامعتبر است.')
    return dict(row)


def current_user(user: dict[str, Any] | None = Depends(current_user_optional)) -> dict[str, Any]:
    if not user:
        raise HTTPException(status_code=401, detail='ابتدا وارد حساب شوید.')
    return user


def require_roles(*roles: str):
    def dep(user: dict[str, Any] = Depends(current_user)) -> dict[str, Any]:
        if user['role'] not in roles:
            raise HTTPException(status_code=403, detail='دسترسی کافی ندارید.')
        return user
    return dep


def require_owner(user: dict[str, Any] = Depends(current_user)) -> dict[str, Any]:
    if user['role'] != 'admin' or not bool(user.get('is_owner')):
        raise HTTPException(status_code=403, detail='این عملیات فقط در اختیار ادمین اصلی است.')
    return user


def audit(user_id: int | None, action: str, details: dict[str, Any] | None = None) -> None:
    with get_db() as db:
        db.execute("INSERT INTO audit_logs(user_id, action, details, created_at) VALUES (?, ?, ?, ?)", (user_id, action, json.dumps(details or {}, ensure_ascii=False), now_iso()))


def _local_now() -> datetime:
    return datetime.now(timezone.utc) + timedelta(minutes=LOCAL_TIMEZONE_OFFSET_MINUTES)


def _quota_period_keys() -> tuple[str, str]:
    local = _local_now()
    return local.strftime('%Y-%m-%d'), local.strftime('%Y-%m')


def _refresh_all_quota_periods(db: sqlite3.Connection) -> None:
    day_key, month_key = _quota_period_keys()
    db.execute(
        """UPDATE users SET daily_questions_used=0,daily_quota_date=?
           WHERE daily_quota_date IS NULL OR daily_quota_date<>?""",
        (day_key, day_key),
    )
    db.execute(
        """UPDATE users SET monthly_questions_used=0,monthly_quota_month=?
           WHERE monthly_quota_month IS NULL OR monthly_quota_month<>?""",
        (month_key, month_key),
    )


def _persistent_counter(identity_key: str, window_type: str, window_key: str, limit: int) -> int:
    if limit <= 0:
        return 0
    ts = now_iso()
    with get_db() as db:
        db.execute('BEGIN IMMEDIATE')
        row = db.execute(
            "SELECT count FROM request_counters WHERE identity_key=? AND window_type=? AND window_key=?",
            (identity_key, window_type, window_key),
        ).fetchone()
        count = int(row['count'] or 0) if row else 0
        if count >= limit:
            db.rollback()
            raise HTTPException(status_code=429, detail='سقف درخواست این بازه زمانی تمام شده است.')
        db.execute(
            """INSERT INTO request_counters(identity_key,window_type,window_key,count,updated_at)
               VALUES(?,?,?,?,?) ON CONFLICT(identity_key,window_type,window_key)
               DO UPDATE SET count=request_counters.count+1,updated_at=excluded.updated_at""",
            (identity_key, window_type, window_key, 1, ts),
        )
        # Bounded cleanup keeps the limiter stable across redeploys without unbounded growth.
        if secrets.randbelow(100) == 0:
            cutoff = (datetime.now(timezone.utc)-timedelta(days=RATE_LIMIT_RETENTION_DAYS)).isoformat()
            db.execute("DELETE FROM request_counters WHERE updated_at<?", (cutoff,))
        db.commit()
    return count + 1


def enforce_rate_limit(
    key: str,
    *,
    per_minute: int | None = None,
    daily_limit: int = 0,
    monthly_limit: int = 0,
) -> None:
    """Atomically enforce persistent minute/day/month windows.

    All counters are checked before any is incremented. A request rejected by the
    daily or monthly ceiling therefore does not consume another minute counter.
    """
    current = _local_now()
    windows = [
        ('minute', current.strftime('%Y-%m-%dT%H:%M'), per_minute or REQUESTS_PER_MINUTE),
        ('day', current.strftime('%Y-%m-%d'), daily_limit),
        ('month', current.strftime('%Y-%m'), monthly_limit),
    ]
    windows = [(kind, period, int(limit)) for kind, period, limit in windows if int(limit or 0) > 0]
    if not windows:
        return
    ts = now_iso()
    with get_db() as db:
        db.execute('BEGIN IMMEDIATE')
        try:
            for kind, period, limit in windows:
                row = db.execute(
                    "SELECT count FROM request_counters WHERE identity_key=? AND window_type=? AND window_key=?",
                    (key, kind, period),
                ).fetchone()
                if row and int(row['count'] or 0) >= limit:
                    label = {'minute':'دقیقه‌ای','day':'روزانه','month':'ماهانه'}[kind]
                    raise HTTPException(status_code=429, detail=f'سقف درخواست {label} تمام شده است.')
            for kind, period, _limit in windows:
                db.execute(
                    """INSERT INTO request_counters(identity_key,window_type,window_key,count,updated_at)
                       VALUES(?,?,?,?,?) ON CONFLICT(identity_key,window_type,window_key)
                       DO UPDATE SET count=request_counters.count+1,updated_at=excluded.updated_at""",
                    (key, kind, period, 1, ts),
                )
            if secrets.randbelow(100) == 0:
                cutoff = (datetime.now(timezone.utc)-timedelta(days=RATE_LIMIT_RETENTION_DAYS)).isoformat()
                db.execute("DELETE FROM request_counters WHERE updated_at<?", (cutoff,))
            db.commit()
        except Exception:
            db.rollback()
            raise


_PERSIAN_STOPWORDS = {
    "از", "به", "در", "با", "برای", "و", "یا", "که", "را", "این", "آن", "یک", "چی", "چه",
    "چطور", "چگونه", "کدام", "است", "هست", "هستم", "هستند", "بود", "شد", "شود", "می", "من",
    "شما", "ما", "لطفا", "لطفاً", "درباره", "مورد", "بگو", "کن", "کرد", "آیا", "روی", "تا",
}
_SEARCH_ALIASES = {
    "لغو": "کنسلی", "لغوی": "کنسلی", "جریمه": "کنسلی", "بازپرداخت": "استرداد",
    "قیمت": "هزینه", "مبلغ": "هزینه", "بها": "هزینه", "راهنما": "آموزش",
    "ثبتنام": "ثبت نام", "نامنویسی": "ثبت نام", "پشتیبانی": "تیکت", "درخواست": "تیکت",
}
_PERSIAN_SUFFIXES = (
    "هایشان", "هایتان", "هایمان", "های", "هایی", "ها", "ترین", "تر", "شان", "تان", "مان",
    "یم", "ید", "ند", "ام", "ات", "اش", "ای", "ی",
)


def reserve_question_quota(user: dict[str, Any] | None) -> bool:
    """Atomically reserve lifetime, daily and monthly quota for a registered account."""
    if not user:
        return False
    day_key, month_key = _quota_period_keys()
    with get_db() as db:
        db.execute('BEGIN IMMEDIATE')
        row = db.execute(
            """SELECT question_limit,questions_used,daily_question_limit,daily_questions_used,
                      daily_quota_date,monthly_question_limit,monthly_questions_used,monthly_quota_month
               FROM users WHERE id=? AND is_active=1""",
            (user['id'],),
        ).fetchone()
        if not row:
            db.rollback()
            raise HTTPException(status_code=401, detail='حساب کاربری پیدا نشد یا غیرفعال است.')
        lifetime_used = int(row['questions_used'] or 0)
        daily_used = int(row['daily_questions_used'] or 0) if row['daily_quota_date'] == day_key else 0
        monthly_used = int(row['monthly_questions_used'] or 0) if row['monthly_quota_month'] == month_key else 0
        checks = [
            ('کل', row['question_limit'], lifetime_used),
            ('روزانه', row['daily_question_limit'], daily_used),
            ('ماهانه', row['monthly_question_limit'], monthly_used),
        ]
        for label, limit_value, used in checks:
            if limit_value is not None and used >= int(limit_value):
                db.rollback()
                raise HTTPException(
                    status_code=429,
                    detail=f"سهمیه سؤال {label} این حساب تمام شده است ({used} از {int(limit_value)}). مدیر باید سهمیه را افزایش دهد یا دوره جدید آغاز شود.",
                )
        db.execute(
            """UPDATE users SET questions_used=?,daily_questions_used=?,monthly_questions_used=?,
                      daily_quota_date=?,monthly_quota_month=? WHERE id=?""",
            (lifetime_used+1, daily_used+1, monthly_used+1, day_key, month_key, user['id']),
        )
        db.commit()
    return True


def refund_question_quota(user: dict[str, Any] | None, reserved: bool) -> None:
    if not user or not reserved:
        return
    day_key, month_key = _quota_period_keys()
    with get_db() as db:
        db.execute(
            """UPDATE users SET questions_used=MAX(0,questions_used-1),
               daily_questions_used=CASE WHEN daily_quota_date=? THEN MAX(0,daily_questions_used-1) ELSE daily_questions_used END,
               monthly_questions_used=CASE WHEN monthly_quota_month=? THEN MAX(0,monthly_questions_used-1) ELSE monthly_questions_used END
               WHERE id=?""",
            (day_key, month_key, user['id']),
        )


def question_quota_snapshot(user_id: int | None) -> dict[str, Any] | None:
    if user_id is None:
        return None
    day_key, month_key = _quota_period_keys()
    with get_db() as db:
        row = db.execute(
            """SELECT question_limit,questions_used,daily_question_limit,daily_questions_used,daily_quota_date,
                      monthly_question_limit,monthly_questions_used,monthly_quota_month
               FROM users WHERE id=?""",
            (user_id,),
        ).fetchone()
    if not row:
        return None
    lifetime_limit = row['question_limit']
    lifetime_used = int(row['questions_used'] or 0)
    daily_used = int(row['daily_questions_used'] or 0) if row['daily_quota_date'] == day_key else 0
    monthly_used = int(row['monthly_questions_used'] or 0) if row['monthly_quota_month'] == month_key else 0
    def section(limit_value: Any, used: int) -> dict[str, int | None]:
        limit_int = int(limit_value) if limit_value is not None else None
        return {'limit': limit_int, 'used': used, 'remaining': max(0, limit_int-used) if limit_int is not None else None}
    return {
        **section(lifetime_limit, lifetime_used),
        'lifetime': section(lifetime_limit, lifetime_used),
        'daily': section(row['daily_question_limit'], daily_used),
        'monthly': section(row['monthly_question_limit'], monthly_used),
        'daily_period': day_key,
        'monthly_period': month_key,
    }


def normalize_text(value: str) -> str:
    value = unicodedata.normalize("NFKC", str(value or "")).lower()
    value = value.translate(str.maketrans({
        "ي": "ی", "ى": "ی", "ك": "ک", "ة": "ه", "ۀ": "ه", "ؤ": "و", "إ": "ا", "أ": "ا",
        "۰": "0", "۱": "1", "۲": "2", "۳": "3", "۴": "4", "۵": "5", "۶": "6", "۷": "7", "۸": "8", "۹": "9",
    }))
    value = value.replace("\u200c", " ").replace("\u200f", " ").replace("\u200e", " ")
    value = re.sub(r"[\u064b-\u065f\u0670\u06d6-\u06ed]", "", value)
    value = re.sub(r"[^\w\u0600-\u06ff]+", " ", value)
    return re.sub(r"\s+", " ", value).strip()


def _stem_search_token(token: str) -> str:
    token = _SEARCH_ALIASES.get(token, token)
    if token.startswith("نمی") and len(token) > 6:
        token = token[3:]
    elif token.startswith("می") and len(token) > 5:
        token = token[2:]
    for suffix in _PERSIAN_SUFFIXES:
        if token.endswith(suffix) and len(token) - len(suffix) >= 3:
            token = token[:-len(suffix)]
            break
    return _SEARCH_ALIASES.get(token, token)


def search_tokens(value: str) -> list[str]:
    tokens: list[str] = []
    for raw in normalize_text(value).split():
        if len(raw) < 2 or raw in _PERSIAN_STOPWORDS:
            continue
        alias = _SEARCH_ALIASES.get(raw, raw)
        for candidate in alias.split():
            stem = _stem_search_token(candidate)
            if len(stem) >= 2 and stem not in _PERSIAN_STOPWORDS and stem not in tokens:
                tokens.append(stem)
    return tokens


def build_fts_query(question: str) -> str:
    terms = search_tokens(question)
    if not terms:
        terms = [token for token in normalize_text(question).split() if len(token) >= 2]
    if not terms:
        return 'barsan'
    unique: list[str] = []
    for term in terms[:16]:
        if term not in unique:
            unique.append(term)
    return ' OR '.join(f'{term}*' if len(term) >= 3 else f'"{term}"' for term in unique)


def _fuzzy_token_score(query_tokens: list[str], haystack_tokens: list[str]) -> float:
    if not query_tokens or not haystack_tokens:
        return 0.0
    haystack_set = set(haystack_tokens)
    total = 0.0
    for query_token in query_tokens:
        if query_token in haystack_set:
            total += 1.0
            continue
        if any(
            len(query_token) >= 3 and (candidate.startswith(query_token) or query_token.startswith(candidate))
            for candidate in haystack_set
        ):
            total += 0.86
            continue
        best = 0.0
        for candidate in haystack_tokens:
            if abs(len(candidate) - len(query_token)) > 4:
                continue
            best = max(best, SequenceMatcher(None, query_token, candidate).ratio())
            if best >= 0.92:
                break
        if best >= 0.72:
            total += best * 0.72
    return total / len(query_tokens)


def _retrieval_score(question: str, content: str, file_name: str = "") -> float:
    q_norm = normalize_text(question)
    c_norm = normalize_text(content)
    q_tokens = search_tokens(question)
    c_tokens = search_tokens(content)
    if not q_tokens:
        return 1.0 if q_norm and q_norm in c_norm else 0.0
    coverage = _fuzzy_token_score(q_tokens, c_tokens)
    exact = sum(1 for token in q_tokens if token in c_tokens) / len(q_tokens)
    phrase_bonus = 0.18 if len(q_norm) >= 6 and q_norm in c_norm else 0.0
    filename_bonus = 0.10 * _fuzzy_token_score(q_tokens, search_tokens(file_name)) if file_name else 0.0
    return min(1.5, coverage * 0.72 + exact * 0.28 + phrase_bonus + filename_bonus)

def allowed_visibilities(user: dict[str, Any] | None, integration: bool = False) -> tuple[str, ...]:
    if integration or user is None:
        return ('public',)
    if user['role'] in {'admin', 'manager'}:
        return ('public', 'authenticated', 'internal')
    return ('public', 'authenticated')


def _json_list(value: Any) -> list[Any]:
    if isinstance(value, list):
        return value
    try:
        parsed = json.loads(value or '[]')
        return parsed if isinstance(parsed, list) else []
    except (TypeError, ValueError, json.JSONDecodeError):
        return []


def content_accessible(row: Any, user: dict[str, Any] | None, integration: bool = False) -> bool:
    item = dict(row)
    visibility = str(item.get('visibility') or 'public')
    if visibility not in allowed_visibilities(user, integration):
        return False
    roles = {str(x) for x in _json_list(item.get('allowed_roles_json')) if str(x)}
    user_ids = {int(x) for x in _json_list(item.get('allowed_user_ids_json')) if str(x).isdigit()}
    department = str(item.get('department') or '').strip().lower()
    if roles and (not user or user.get('role') not in roles):
        return False
    if user_ids and (not user or int(user.get('id') or 0) not in user_ids):
        return False
    if department and (not user or str(user.get('department') or '').strip().lower() != department):
        return False
    return True


def _validate_archive_safety(data: bytes) -> None:
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            infos=archive.infolist()
            if len(infos)>5000:
                raise HTTPException(status_code=400,detail='تعداد فایل‌های داخلی سند بیش از حد مجاز است.')
            expanded=sum(max(0,i.file_size) for i in infos)
            if expanded>MAX_ARCHIVE_EXPANDED_MB*1024*1024:
                raise HTTPException(status_code=400,detail='حجم بازشده سند بیش از حد مجاز است.')
            compressed=max(1,sum(max(0,i.compress_size) for i in infos))
            if expanded/compressed>150:
                raise HTTPException(status_code=400,detail='نسبت فشرده‌سازی سند غیرعادی است.')
    except zipfile.BadZipFile as exc:
        raise HTTPException(status_code=400,detail='ساختار فایل Office معتبر نیست.') from exc



def _run_coro_sync(coro: Any) -> Any:
    """Run async provider work safely from synchronous FastAPI worker threads."""
    try:
        asyncio.get_running_loop()
    except RuntimeError:
        return asyncio.run(coro)
    result: dict[str, Any] = {}
    errors: list[BaseException] = []
    def runner() -> None:
        try:
            result['value'] = asyncio.run(coro)
        except BaseException as exc:
            errors.append(exc)
    thread=threading.Thread(target=runner,daemon=True)
    thread.start();thread.join()
    if errors: raise errors[0]
    return result.get('value')


def _normalize_extracted_text(text: str) -> str:
    text = unicodedata.normalize('NFKC', str(text or ''))
    text = re.sub(r'[\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff\ufffd]', '', text)
    text = text.translate(str.maketrans({'ي':'ی','ى':'ی','ك':'ک','ة':'ه'}))
    text = re.sub(r'\r\n?', '\n', text)
    text = re.sub(r'[ \t]+', ' ', text)
    text = re.sub(r'\n{4,}', '\n\n\n', text).strip()
    return text



def _vision_model_for_slot(slot: int) -> str:
    return {1:AI_VISION_MODEL_1,2:AI_VISION_MODEL_2,3:AI_VISION_MODEL_3,4:AI_VISION_MODEL_4}.get(slot,'')


async def _generate_vision_text(messages: list[dict[str, Any]]) -> str:
    """Use only explicitly configured vision models and a thread-local HTTP client."""
    errors=[]
    timeout=httpx.Timeout(AI_TIMEOUT_SECONDS,connect=min(20.0,AI_TIMEOUT_SECONDS),read=AI_TIMEOUT_SECONDS,write=AI_TIMEOUT_SECONDS,pool=20.0)
    async with httpx.AsyncClient(timeout=timeout,follow_redirects=True) as client:
        for slot in configured_ai_slots():
            model=_vision_model_for_slot(int(slot['slot']))
            if not model: continue
            headers={"Content-Type":"application/json",AI_AUTH_HEADER:f"{AI_AUTH_SCHEME} {slot['api_key']}".strip()}
            token_parameters=['max_tokens','max_completion_tokens'] if AI_TOKEN_PARAMETER=='auto' else [AI_TOKEN_PARAMETER]
            for token_parameter in token_parameters:
                payload={'model':model,'messages':messages,token_parameter:PDF_VISION_MAX_TOKENS,'stream':False}
                if AI_SEND_TEMPERATURE:payload['temperature']=0.0
                for attempt in range(AI_MAX_RETRIES+1):
                    try:
                        response=await client.post(f"{slot['base_url']}{AI_CHAT_COMPLETIONS_PATH}",headers=headers,json=payload,timeout=timeout)
                        if response.status_code>=400:
                            detail=response.text[:300]
                            if response.status_code in {400,404,422}:
                                errors.append(f"API {slot['slot']} مدل {model}: HTTP {response.status_code} {detail}")
                                break
                            if response.status_code in {408,409,425,429,500,502,503,504} and attempt<AI_MAX_RETRIES:
                                await asyncio.sleep(min(2**attempt,4));continue
                            errors.append(f"API {slot['slot']}: HTTP {response.status_code} {detail}")
                            break
                        data=response.json();choices=data.get('choices') or []
                        if not choices: raise RuntimeError('پاسخ تصویری خالی بود.')
                        raw=(choices[0].get('message') or {}).get('content')
                        if isinstance(raw,list):
                            text='\n'.join(str(x.get('text') or x.get('content') or '') for x in raw if isinstance(x,dict)).strip()
                        else:text=str(raw or choices[0].get('text') or '').strip()
                        if text:return text
                        raise RuntimeError('متن خروجی تصویر خالی بود.')
                    except Exception as exc:
                        if attempt<AI_MAX_RETRIES:
                            await asyncio.sleep(min(2**attempt,4));continue
                        errors.append(f"API {slot['slot']}: {sanitize_answer_text(str(exc))[:180]}")
                # Try the alternate token parameter before moving to another provider.
    if not any(_vision_model_for_slot(i) for i in range(1,5)):
        raise RuntimeError('هیچ مدل تصویری در AI_VISION_MODEL_1..4 تنظیم نشده است.')
    raise RuntimeError('پردازش تصویر با APIهای تصویری ناموفق بود. '+(' | '.join(errors[-3:])))


async def _vision_read_pdf_page(page_number: int, image_bytes: bytes, existing_text: str, image_count: int) -> str:
    encoded=base64.b64encode(image_bytes).decode('ascii')
    prompt=(
        f"این تصویر صفحه {page_number} یک سند سازمانی فارسی است. تعداد تصاویر داخلی صفحه: {image_count}. "
        "تمام متن قابل مشاهده، جدول‌ها، اعداد، واحدها، عنوان‌ها، پاورقی‌ها، تبصره‌ها، شرط‌ها و استثناها را دقیق استخراج کن. "
        "قاعده اصلی را از حالت استثنایی جدا نگه دار و هیچ مقدار یا توضیحی از خودت اضافه نکن. "
        "اگر نمودار یا تصویر حاوی مفهوم عملی است، آن را کوتاه و عینی توصیف کن. خروجی فقط متن فارسی قابل جستجو باشد."
    )
    if existing_text:
        prompt += f"\nمتن استخراج‌شده فعلی صفحه برای تطبیق و رفع جاافتادگی:\n{existing_text[:5000]}"
    messages=[{'role':'user','content':[
        {'type':'text','text':prompt},
        {'type':'image_url','image_url':{'url':f'data:image/png;base64,{encoded}','detail':'high'}},
    ]}]
    answer=await _generate_vision_text(messages)
    return _normalize_extracted_text(answer)


async def _extract_pdf_with_vision_async(source: bytes | Path, progress_callback: Callable[[int, str], None] | None = None) -> str:
    is_path=isinstance(source,Path)
    reader=PdfReader(str(source)) if is_path else PdfReader(io.BytesIO(source))
    if len(reader.pages)>MAX_PDF_PAGES:
        raise HTTPException(status_code=400,detail='تعداد صفحات PDF بیش از حد مجاز است.')
    pdf_doc=(fitz.open(str(source)) if is_path else fitz.open(stream=source,filetype='pdf')) if fitz is not None else None
    base_by_page: dict[int,str] = {}
    visual_by_page: dict[int,str] = {}
    vision_candidates: list[tuple[int, Any, str, int]] = []
    for index,page in enumerate(reader.pages):
        page_number=index+1
        page_text=_normalize_extracted_text((page.extract_text() or '').strip())
        base_by_page[page_number]=page_text
        image_count=0
        if pdf_doc is not None and index<len(pdf_doc):
            try: image_count=len(pdf_doc[index].get_images(full=True))
            except Exception: image_count=0
        if PDF_VISION_ENABLED and pdf_doc is not None and (image_count>0 or len(normalize_text(page_text))<PDF_VISION_MIN_TEXT_CHARS):
            vision_candidates.append((page_number,pdf_doc[index],page_text,image_count))
    if progress_callback:
        progress_callback(28,'بررسی تصاویر، جداول و صفحات اسکن‌شده PDF')
    processed=failures=0
    limited_candidates=vision_candidates[:PDF_VISION_MAX_PAGES]
    for candidate_index,(page_number,page_obj,page_text,image_count) in enumerate(limited_candidates,1):
        try:
            zoom=PDF_VISION_DPI/72.0
            pix=page_obj.get_pixmap(matrix=fitz.Matrix(zoom,zoom),alpha=False)
            image_bytes=pix.tobytes('png')
            if len(image_bytes)>PDF_VISION_MAX_RENDER_MB*1024*1024:
                reduced=max(1.0,zoom*0.72)
                pix=page_obj.get_pixmap(matrix=fitz.Matrix(reduced,reduced),alpha=False)
                image_bytes=pix.tobytes('png')
            visual_text=await _vision_read_pdf_page(page_number,image_bytes,page_text,image_count)
            if visual_text:
                visual_by_page[page_number]=visual_text
                processed+=1
        except Exception:
            failures+=1
        if progress_callback:
            pct=28+int(20*candidate_index/max(1,len(limited_candidates)))
            progress_callback(min(48,pct),f'تحلیل تصویری صفحه {page_number} از PDF')
    if pdf_doc is not None: pdf_doc.close()
    page_outputs=[]
    for page_number in range(1,len(reader.pages)+1):
        sections=[]
        if base_by_page.get(page_number):
            sections.append(base_by_page[page_number])
        if visual_by_page.get(page_number):
            sections.append('جزئیات استخراج‌شده از تصویر، جدول یا اسکن صفحه:\n'+visual_by_page[page_number])
        if sections:
            page_outputs.append(f'--- صفحه {page_number} ---\n'+'\n\n'.join(sections))
    if PDF_VISION_ENABLED and fitz is None:
        page_outputs.append('--- هشدار پردازش تصویری ---\nکتابخانه PyMuPDF نصب نیست؛ تصاویر PDF بررسی نشدند.')
    if len(vision_candidates)>PDF_VISION_MAX_PAGES:
        page_outputs.append(f'--- وضعیت پردازش تصویری ---\n{len(vision_candidates)-PDF_VISION_MAX_PAGES} صفحه تصویری به‌دلیل سقف تنظیم‌شده بررسی نشد.')
    if progress_callback and vision_candidates:
        progress_callback(49,f'تحلیل تصویری کامل شد: {processed} صفحه موفق، {failures} صفحه ناموفق')
    return '\n\n'.join(page_outputs)

def extract_text(filename: str, data: bytes, progress_callback: Callable[[int, str], None] | None = None) -> str:
    suffix = Path(filename).suffix.lower()
    if suffix in {'.txt', '.md', '.csv'}:
        try:
            text = data.decode('utf-8-sig')
        except UnicodeDecodeError:
            text = data.decode('cp1256', errors='replace')
    elif suffix == '.json':
        try:
            decoded = data.decode('utf-8-sig')
        except UnicodeDecodeError:
            decoded = data.decode('cp1256', errors='replace')
        try:
            text = json.dumps(json.loads(decoded), ensure_ascii=False, indent=2)
        except json.JSONDecodeError:
            text = decoded
    elif suffix in {'.html', '.htm'}:
        text = BeautifulSoup(data, 'html.parser').get_text('\n')
    elif suffix == '.pdf':
        text = _run_coro_sync(_extract_pdf_with_vision_async(data,progress_callback))
    elif suffix == '.docx':
        _validate_archive_safety(data)
        doc = Document(io.BytesIO(data))
        out = [paragraph.text.strip() for paragraph in doc.paragraphs if paragraph.text.strip()]
        for table_index, table in enumerate(doc.tables, 1):
            out.append(f'--- جدول {table_index} ---')
            for row in table.rows:
                values = [cell.text.strip() for cell in row.cells]
                if any(values):
                    out.append(' | '.join(values))
        text = '\n'.join(out)
    elif suffix == '.xlsx':
        _validate_archive_safety(data)
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        out = []
        for ws in wb.worksheets:
            out.append(f'--- شیت: {ws.title} ---')
            for row in ws.iter_rows(values_only=True):
                values = ['' if value is None else str(value) for value in row]
                if any(value.strip() for value in values):
                    out.append(' | '.join(values))
        text = '\n'.join(out)
    else:
        raise HTTPException(status_code=400, detail='فرمت مجاز: PDF, DOCX, XLSX, CSV, TXT, JSON, HTML, MD')
    text = unicodedata.normalize('NFKC', text)
    text = re.sub(r'[\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff\ufffd]', '', text)
    text = text.translate(str.maketrans({'ي':'ی','ى':'ی','ك':'ک','ة':'ه'}))
    text = re.sub(r'\r\n?', '\n', text)
    text = re.sub(r'[ \t]+', ' ', text)
    text = re.sub(r'\n{4,}', '\n\n\n', text).strip()
    if len(text) > MAX_ARCHIVE_EXPANDED_MB * 1024 * 1024:
        raise HTTPException(status_code=400, detail='متن استخراج‌شده بیش از حد مجاز است.')
    if len(normalize_text(text)) < MIN_EXTRACTED_TEXT_CHARS:
        raise HTTPException(
            status_code=400,
            detail='متن قابل جستجوی کافی از فایل استخراج نشد. برای PDF تصویری، مدل تصویری را در AI_VISION_MODEL_1..4 تنظیم و فایل را دوباره ایندکس کنید.',
        )
    return text


def extract_text_from_path(filename: str, path: Path, progress_callback: Callable[[int,str],None] | None = None) -> str:
    if Path(filename).suffix.lower()=='.pdf':
        text=_run_coro_sync(_extract_pdf_with_vision_async(path,progress_callback))
        text=unicodedata.normalize('NFKC',text)
        text=re.sub(r'[\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff\ufffd]','',text)
        text=text.translate(str.maketrans({'ي':'ی','ى':'ی','ك':'ک','ة':'ه'}))
        text=re.sub(r'\r\n?','\n',text);text=re.sub(r'[ \t]+',' ',text);text=re.sub(r'\n{4,}','\n\n\n',text).strip()
        if len(normalize_text(text))<MIN_EXTRACTED_TEXT_CHARS:
            raise HTTPException(status_code=400,detail='متن قابل جستجوی کافی از فایل استخراج نشد.')
        return text
    return extract_text(filename,path.read_bytes(),progress_callback)


def _is_heading_line(line: str) -> bool:
    clean = line.strip()
    if not clean or len(clean) > 140:
        return False
    return bool(
        clean.startswith(('--- ', '#', 'فصل ', 'بخش ', 'ماده ', 'تبصره ', 'سؤال ', 'سوال '))
        or clean.endswith((':', '：'))
        or re.match(r'^(?:\d+|[۰-۹]+)[\).\-:]\s+', clean)
    )


def _split_long_block(block: str, size: int) -> list[str]:
    sentences = [x.strip() for x in re.split(r'(?<=[\.؟!؛])\s+|\n+', block) if x.strip()]
    if not sentences:
        return [block[i:i+size] for i in range(0, len(block), size)]
    out: list[str] = []
    current = ''
    for sentence in sentences:
        if current and len(current) + len(sentence) + 1 > size:
            out.append(current.strip())
            current = ''
        if len(sentence) > size:
            if current:
                out.append(current.strip()); current = ''
            for offset in range(0, len(sentence), size):
                out.append(sentence[offset:offset+size].strip())
        else:
            current = f'{current} {sentence}'.strip()
    if current:
        out.append(current.strip())
    return [x for x in out if x]


def chunk_text(text: str, size: int | None = None, overlap: int | None = None) -> list[str]:
    """Structure-aware chunking that keeps headings, paragraphs, pages and tables together."""
    size = size or RETRIEVAL_CHUNK_SIZE
    overlap = RETRIEVAL_CHUNK_OVERLAP if overlap is None else overlap
    txt = re.sub(r'\r\n?', '\n', text).strip()
    if not txt:
        return []
    raw_blocks = [b.strip() for b in re.split(r'\n\s*\n+', txt) if b.strip()]
    blocks: list[str] = []
    current_heading = ''
    for raw in raw_blocks:
        lines = [line.strip() for line in raw.splitlines() if line.strip()]
        if not lines:
            continue
        if _is_heading_line(lines[0]):
            current_heading = lines[0]
        body = '\n'.join(lines)
        if current_heading and not body.startswith(current_heading):
            body = f'{current_heading}\n{body}'
        blocks.extend(_split_long_block(body, size))
    chunks: list[str] = []
    current = ''
    for block in blocks:
        candidate = f'{current}\n\n{block}'.strip() if current else block
        if current and len(candidate) > size:
            chunks.append(current.strip())
            tail = current[-overlap:].strip() if overlap else ''
            current = f'{tail}\n\n{block}'.strip() if tail else block
            if len(current) > size * 1.35:
                parts = _split_long_block(current, size)
                chunks.extend(parts[:-1])
                current = parts[-1] if parts else ''
        else:
            current = candidate
    if current:
        chunks.append(current.strip())
    # Deduplicate overlap-only duplicates while preserving order.
    result: list[str] = []
    seen: set[str] = set()
    for chunk in chunks:
        key = hashlib.sha1(normalize_text(chunk).encode('utf-8'), usedforsecurity=False).hexdigest()
        if chunk and key not in seen:
            result.append(chunk); seen.add(key)
    return result


_SEMANTIC_GROUPS = [
    {'لغو','کنسلی','فسخ','خاتمه','پایان','انصراف'},
    {'قیمت','هزینه','مبلغ','تعرفه','بها','پرداخت'},
    {'بازپرداخت','استرداد','عودت','برگشت'},
    {'ثبت نام','ثبتنام','نامنویسی','عضویت'},
    {'پشتیبانی','تیکت','درخواست','پیگیری','کارشناس'},
    {'رمز','گذرواژه','پسورد','ورود','لاگین'},
    {'مرخصی','تعطیلی','غیبت','استراحت'},
    {'قرارداد','همکاری','توافق','تعهد'},
    {'ارسال','تحویل','بارگذاری','آپلود'},
]


def _semantic_profile(text: str) -> tuple[dict[str, float], set[str]]:
    normalized = normalize_text(text)
    tokens = search_tokens(text)
    expanded = set(tokens)
    normalized_tokens = set(normalized.split())
    for group in _SEMANTIC_GROUPS:
        if group & (expanded | normalized_tokens):
            expanded.update(_stem_search_token(x.replace(' ', '')) for x in group)
    weights: dict[str, float] = {token: 1.0 for token in expanded if len(token) >= 2}
    ordered = [t for t in tokens if len(t) >= 2]
    for i in range(len(ordered)-1):
        weights[f'{ordered[i]}_{ordered[i+1]}'] = 1.35
    compact = normalized.replace(' ', '')
    ngrams: set[str] = set()
    if len(compact) >= 4:
        for i in range(min(len(compact)-2, 240)):
            gram = compact[i:i+3]
            if len(gram) == 3:
                ngrams.add(gram)
    return weights, ngrams


def _semantic_bucket_values(text: str) -> list[str]:
    weights, ngrams = _semantic_profile(text)
    values = list(weights.keys()) + sorted(ngrams)[:SEMANTIC_BUCKET_LIMIT]
    buckets: list[str] = []
    for value in values:
        bucket = hashlib.blake2b(value.encode('utf-8'), digest_size=6).hexdigest()
        if bucket not in buckets:
            buckets.append(bucket)
        if len(buckets) >= SEMANTIC_BUCKET_LIMIT:
            break
    return buckets


def _semantic_similarity(question: str, terms_json: str | None, ngrams_json: str | None, fallback_text: str = '') -> float:
    q_weights, q_ngrams = _semantic_profile(question)
    try:
        d_weights = {str(k): float(v) for k,v in json.loads(terms_json or '{}').items()}
        d_ngrams = set(json.loads(ngrams_json or '[]'))
    except (ValueError, TypeError, json.JSONDecodeError):
        d_weights, d_ngrams = _semantic_profile(fallback_text)
    if not q_weights or not d_weights:
        term_score = 0.0
    else:
        dot = sum(weight * d_weights.get(term, 0.0) for term, weight in q_weights.items())
        q_norm = math.sqrt(sum(v*v for v in q_weights.values()))
        d_norm = math.sqrt(sum(v*v for v in d_weights.values()))
        term_score = dot / (q_norm*d_norm) if q_norm and d_norm else 0.0
    ngram_score = len(q_ngrams & d_ngrams) / len(q_ngrams | d_ngrams) if q_ngrams and d_ngrams else 0.0
    return min(1.0, term_score * 0.78 + ngram_score * 0.22)


def index_semantic_chunks(db: sqlite3.Connection, document_id: str, parts: list[str]) -> None:
    db.execute('DELETE FROM chunk_semantic_buckets WHERE document_id=?', (document_id,))
    db.execute('DELETE FROM chunk_semantic WHERE document_id=?', (document_id,))
    semantic_rows=[]; bucket_rows=[]; ts=now_iso()
    for idx, content in enumerate(parts):
        weights, ngrams = _semantic_profile(content)
        semantic_rows.append((document_id, idx, json.dumps(weights, ensure_ascii=False, separators=(',',':')), json.dumps(sorted(ngrams), ensure_ascii=False), ts))
        bucket_rows.extend((bucket, document_id, idx) for bucket in _semantic_bucket_values(content))
    if semantic_rows:
        db.executemany('INSERT INTO chunk_semantic(document_id,chunk_index,terms_json,ngrams_json,updated_at) VALUES(?,?,?,?,?)', semantic_rows)
    if bucket_rows:
        db.executemany('INSERT OR IGNORE INTO chunk_semantic_buckets(bucket,document_id,chunk_index) VALUES(?,?,?)', bucket_rows)


def backfill_semantic_index(db: sqlite3.Connection) -> None:
    if not SEMANTIC_SEARCH_ENABLED:
        return
    source_count = int(db.execute('SELECT COUNT(*) FROM chunks').fetchone()[0])
    indexed_count = int(db.execute('SELECT COUNT(*) FROM chunk_semantic').fetchone()[0])
    if source_count == indexed_count:
        return
    document_ids = [row['document_id'] for row in db.execute('SELECT DISTINCT document_id FROM chunks ORDER BY document_id').fetchall()]
    for document_id in document_ids:
        parts = [row['content'] for row in db.execute('SELECT content FROM chunks WHERE document_id=? ORDER BY chunk_index', (document_id,)).fetchall()]
        index_semantic_chunks(db, document_id, parts)


def retrieve(question: str, user: dict[str, Any] | None, integration: bool = False) -> list[dict[str, Any]]:
    """Fast hybrid retrieval: one FTS query, one semantic query, then batched scoring metadata."""
    vis=allowed_visibilities(user,integration)
    placeholders=','.join('?' for _ in vis)
    match_expr=build_fts_query(question)
    candidate_limit=max(RETRIEVAL_TOP_K*8,80)
    query_buckets=_semantic_bucket_values(question) if SEMANTIC_SEARCH_ENABLED else []
    with get_db() as db:
        candidates: dict[tuple[str,int],dict[str,Any]]={}
        try:
            rows=db.execute(
                f"""SELECT document_id,chunk_index,content,file_name,visibility,bm25(chunks_fts) AS rank
                    FROM chunks_fts WHERE chunks_fts MATCH ? AND visibility IN ({placeholders})
                    ORDER BY rank ASC LIMIT ?""",
                (match_expr,*vis,candidate_limit),
            ).fetchall()
        except sqlite3.OperationalError:
            rows=[]
        for row in rows:
            candidates[(row['document_id'],int(row['chunk_index']))]=dict(row)

        if query_buckets:
            bucket_placeholders=','.join('?' for _ in query_buckets)
            semantic_rows=db.execute(
                f"""SELECT b.document_id,b.chunk_index,c.content,d.filename AS file_name,d.visibility,
                           0.0 AS rank,COUNT(*) AS bucket_hits
                    FROM chunk_semantic_buckets b
                    JOIN chunks c ON c.document_id=b.document_id AND c.chunk_index=b.chunk_index
                    JOIN documents d ON d.id=b.document_id
                    WHERE b.bucket IN ({bucket_placeholders}) AND d.visibility IN ({placeholders}) AND d.status='ready'
                    GROUP BY b.document_id,b.chunk_index,c.content,d.filename,d.visibility
                    ORDER BY bucket_hits DESC LIMIT ?""",
                (*query_buckets,*vis,SEMANTIC_CANDIDATE_LIMIT),
            ).fetchall()
            for row in semantic_rows:
                key=(row['document_id'],int(row['chunk_index']))
                if key in candidates:
                    candidates[key]['bucket_hits']=int(row['bucket_hits'])
                else:
                    candidates[key]=dict(row)

        if len(candidates)<RETRIEVAL_TOP_K:
            fallback_rows=db.execute(
                f"""SELECT c.document_id,c.chunk_index,c.content,d.filename AS file_name,d.visibility,0.0 AS rank
                    FROM chunks c JOIN documents d ON d.id=c.document_id
                    WHERE d.visibility IN ({placeholders}) AND d.status='ready'
                    ORDER BY c.id % 997,c.id LIMIT ?""",
                (*vis,min(RETRIEVAL_SCAN_LIMIT,300)),
            ).fetchall()
            for row in fallback_rows:
                candidates.setdefault((row['document_id'],int(row['chunk_index'])),dict(row))

        semantic_map: dict[tuple[str,int],sqlite3.Row]={}
        keys=list(candidates.keys())
        if SEMANTIC_SEARCH_ENABLED and keys:
            for offset in range(0,len(keys),300):
                batch=keys[offset:offset+300]
                where=' OR '.join('(document_id=? AND chunk_index=?)' for _ in batch)
                params=[value for key in batch for value in key]
                for row in db.execute(f'SELECT document_id,chunk_index,terms_json,ngrams_json FROM chunk_semantic WHERE {where}',params).fetchall():
                    semantic_map[(row['document_id'],int(row['chunk_index']))]=row

        scored=[]
        for key,row in candidates.items():
            semantic=semantic_map.get(key)
            lexical=_retrieval_score(question,row['content'],row['file_name'])
            semantic_score=_semantic_similarity(question,semantic['terms_json'] if semantic else None,semantic['ngrams_json'] if semantic else None,row['content']) if SEMANTIC_SEARCH_ENABLED else 0.0
            score=min(1.5,lexical*0.62+semantic_score*0.55+min(0.10,int(row.get('bucket_hits') or 0)*0.008))
            if score<RETRIEVAL_MIN_SCORE: continue
            confidence='high' if score>=RETRIEVAL_HIGH_CONFIDENCE else 'medium' if score>=RETRIEVAL_MEDIUM_CONFIDENCE else 'low'
            scored.append({'source_type':'document','document_id':row['document_id'],'chunk_index':int(row['chunk_index']),
                'content':row['content'],'file_name':row['file_name'],'score':round(score,4),'lexical_score':round(lexical,4),
                'semantic_score':round(semantic_score,4),'confidence':confidence,'rank':float(row.get('rank') or 0.0)})

        scored.sort(key=lambda item:(-item['score'],item['rank'],item['document_id'],item['chunk_index']))
        primary_hits=scored[:RETRIEVAL_TOP_K]
        results=[];covered_chunks={};used_chars=0
        for hit in primary_hits:
            if hit['chunk_index'] in covered_chunks.get(hit['document_id'],set()): continue
            start_index=max(0,hit['chunk_index']-RETRIEVAL_NEIGHBOR_CHUNKS)
            end_index=hit['chunk_index']+RETRIEVAL_NEIGHBOR_CHUNKS
            neighbor_rows=db.execute('SELECT chunk_index,content FROM chunks WHERE document_id=? AND chunk_index BETWEEN ? AND ? ORDER BY chunk_index',(hit['document_id'],start_index,end_index)).fetchall()
            covered_chunks.setdefault(hit['document_id'],set()).update(int(row['chunk_index']) for row in neighbor_rows)
            expanded='\n\n'.join(row['content'].strip() for row in neighbor_rows if row['content'].strip()) or hit['content']
            remaining=RETRIEVAL_MAX_CONTEXT_CHARS-used_chars
            if remaining<=0: break
            if len(expanded)>remaining: expanded=expanded[:remaining].rsplit(' ',1)[0].rstrip() or expanded[:remaining]
            used_chars+=len(expanded)
            results.append({**hit,'content':expanded,'excerpt':expanded[:500]})
            if used_chars>=RETRIEVAL_MAX_CONTEXT_CHARS: break
    return results


def create_conversation(user_id: int | None, external_user_id: str | None, title: str) -> str:
    cid = str(uuid.uuid4())
    ts = now_iso()
    with get_db() as db:
        db.execute("INSERT INTO conversations(id, user_id, external_user_id, title, created_at, updated_at) VALUES (?, ?, ?, ?, ?, ?)", (cid, user_id, external_user_id, title[:120], ts, ts))
    return cid


def ensure_conversation_access(conversation_id: str, user: dict[str, Any] | None, external_user_id: str | None = None) -> sqlite3.Row:
    with get_db() as db:
        row = db.execute("SELECT * FROM conversations WHERE id = ?", (conversation_id,)).fetchone()
    if not row:
        raise HTTPException(status_code=404, detail='گفت‌وگو پیدا نشد.')
    if user and user['role'] in {'admin', 'manager'}:
        return row
    if user and row['user_id'] == user['id']:
        return row
    if external_user_id and row['external_user_id'] == external_user_id:
        return row
    raise HTTPException(status_code=403, detail='به این گفت‌وگو دسترسی ندارید.')


def parse_integration_keys() -> dict[str, str]:
    try:
        data = json.loads(INTEGRATION_API_KEYS_RAW or '{}')
        if isinstance(data, dict):
            return {str(k): str(v) for k, v in data.items()}
    except json.JSONDecodeError:
        pass
    return {}


def validate_integration_key(value: str | None) -> str:
    if not value:
        raise HTTPException(status_code=401, detail='X-API-Key الزامی است.')
    for name, expected in parse_integration_keys().items():
        if expected and hmac.compare_digest(value, expected):
            return name
    raise HTTPException(status_code=401, detail='کلید اتصال نامعتبر است.')


class LoginInput(BaseModel):
    identifier: str = Field(min_length=1, max_length=200)
    password: str = Field(min_length=1, max_length=200)


class ChatInput(BaseModel):
    message: str = Field(min_length=1, max_length=6000)
    conversation_id: str | None = None


class GuestChatInput(ChatInput):
    external_user_id: str = Field(min_length=8, max_length=200)


class IntegrationChatInput(ChatInput):
    external_user_id: str = Field(min_length=3, max_length=200)


class LocationSearchInput(BaseModel):
    query: str = Field(min_length=3, max_length=1500)
    city: str | None = Field(default=None, max_length=100)
    province: str | None = Field(default=None, max_length=100)


class CreateUserInput(BaseModel):
    username: str = Field(min_length=3, max_length=50)
    password: str = Field(min_length=8, max_length=200)
    name: str = Field(min_length=2, max_length=100)
    email: EmailStr | None = None
    role: str = 'user'
    department: str | None = Field(default=None, max_length=100)
    question_limit: int | None = Field(default=None, ge=0, le=1000000)
    daily_question_limit: int | None = Field(default=None, ge=0, le=1000000)
    monthly_question_limit: int | None = Field(default=None, ge=0, le=10000000)


class UpdateUserInput(BaseModel):
    role: str | None = None
    is_active: bool | None = None
    password: str | None = Field(default=None, min_length=8, max_length=200)
    department: str | None = Field(default=None, max_length=100)
    set_department: bool = False
    question_limit: int | None = Field(default=None, ge=0, le=1000000)
    daily_question_limit: int | None = Field(default=None, ge=0, le=1000000)
    monthly_question_limit: int | None = Field(default=None, ge=0, le=10000000)
    set_question_limit: bool = False
    set_daily_question_limit: bool = False
    set_monthly_question_limit: bool = False
    reset_questions_used: bool = False
    reset_daily_questions_used: bool = False
    reset_monthly_questions_used: bool = False


class FaqInput(BaseModel):
    question: str = Field(min_length=3, max_length=2000)
    answer: str = Field(min_length=1, max_length=20000)
    aliases: list[str] = Field(default_factory=list)
    priority: int = Field(default=100, ge=1, le=999)
    is_active: bool = True
    visibility: str = 'public'
    allowed_roles: list[str] = Field(default_factory=list)
    allowed_user_ids: list[int] = Field(default_factory=list)
    department: str | None = Field(default=None, max_length=100)


class FaqUpdateInput(BaseModel):
    question: str | None = Field(default=None, min_length=3, max_length=2000)
    answer: str | None = Field(default=None, min_length=1, max_length=20000)
    aliases: list[str] | None = None
    priority: int | None = Field(default=None, ge=1, le=999)
    is_active: bool | None = None
    visibility: str | None = None
    allowed_roles: list[str] | None = None
    allowed_user_ids: list[int] | None = None
    department: str | None = Field(default=None, max_length=100)
    set_department: bool = False


class FeedbackInput(BaseModel):
    rating: str
    note: str | None = Field(default=None, max_length=1000)


class RoleInput(BaseModel):
    role: str


class UploadSessionStartInput(BaseModel):
    filename: str = Field(min_length=1, max_length=255)
    size_bytes: int = Field(gt=0)
    visibility: str = 'public'
    content_type: str | None = Field(default=None, max_length=200)


class GoogleDocImportInput(BaseModel):
    url: str = Field(min_length=10, max_length=2000)
    visibility: str = 'public'


@asynccontextmanager
async def lifespan(_: FastAPI):
    global _HTTP_CLIENT, _HEALTH_TASK
    validate_environment()
    init_storage()
    ensure_schema()
    seed_admin()
    _HTTP_CLIENT=httpx.AsyncClient(
        timeout=httpx.Timeout(AI_TIMEOUT_SECONDS,connect=min(20.0,AI_TIMEOUT_SECONDS)),
        limits=httpx.Limits(max_connections=40,max_keepalive_connections=20,keepalive_expiry=30.0),
        follow_redirects=True,
    )
    if HEALTH_MONITOR_ENABLED:
        _HEALTH_TASK=asyncio.create_task(_health_monitor_loop(),name='barsan-health-monitor')
    try:
        yield
    finally:
        if _HEALTH_TASK:
            _HEALTH_TASK.cancel()
            try:
                await _HEALTH_TASK
            except asyncio.CancelledError:
                pass
            _HEALTH_TASK=None
        if _HTTP_CLIENT:
            await _HTTP_CLIENT.aclose()
            _HTTP_CLIENT=None


app = FastAPI(title=APP_NAME, version='24.0.0', description='Barsan R24: source-first Persian RAG, resumable heavy uploads, Google Docs import, fast hybrid search, deterministic math and accurate voice-to-text', lifespan=lifespan)
app.add_middleware(CORSMiddleware, allow_origins=ALLOWED_ORIGINS, allow_credentials=True, allow_methods=['*'], allow_headers=['*'])


@app.get('/healthz')
def healthz() -> dict[str, Any]:
    return {
        'status': 'ok',
        'app': APP_NAME,
        'version': '24.0.0',
        'configuration_warnings': len(_CONFIG_WARNINGS),
    }


@app.get('/readyz')
def readyz() -> JSONResponse:
    db_ok = False
    storage_ok = False
    error = None
    try:
        with get_db() as db:
            db.execute('SELECT 1').fetchone()
        db_ok = True
        probe = UPLOAD_DIR / '.probe'
        probe.write_text('ok', encoding='utf-8')
        probe.unlink(missing_ok=True)
        storage_ok = True
    except Exception as exc:
        error = str(exc)
    code = 200 if db_ok and storage_ok else 503
    return JSONResponse({'status': 'ready' if code == 200 else 'not_ready', 'database': db_ok, 'storage': storage_ok, 'error': error, 'release': 'R24_RESUMABLE_UPLOAD_GOOGLE_DOCS_FAST_VOICE'}, status_code=code)


@app.get('/api/v1/system/info')
def system_info() -> dict[str, Any]:
    return {
        'app': APP_NAME,
        'version': '24.0.0',
        'release': 'R24_RESUMABLE_UPLOAD_GOOGLE_DOCS_FAST_VOICE',
        'environment': ENVIRONMENT,
        'public_base_url': PUBLIC_BASE_URL,
        'ai_provider': AI_PROVIDER,
        'ai_model': active_model_name(),
        'registration_enabled': PUBLIC_REGISTRATION_ENABLED,
    }


@app.post('/api/v1/auth/register')
def register_disabled() -> JSONResponse:
    raise HTTPException(status_code=403, detail='ثبت‌نام عمومی غیرفعال است. حساب کاربری فقط توسط مدیر ایجاد می‌شود.')


def _request_ip(request: Request) -> str:
    forwarded = request.headers.get('x-forwarded-for','').split(',')[0].strip()
    return forwarded or (request.client.host if request.client else 'unknown')


def _login_lock(identifier: str, ip_address: str) -> datetime | None:
    with get_db() as db:
        row=db.execute("SELECT locked_until FROM login_attempts WHERE identifier=? AND ip_address=?",(identifier,ip_address)).fetchone()
    if not row or not row['locked_until']:
        return None
    try:
        locked=datetime.fromisoformat(row['locked_until'])
        if locked.tzinfo is None: locked=locked.replace(tzinfo=timezone.utc)
        return locked.astimezone(timezone.utc)
    except ValueError:
        return None


def _record_login_failure(identifier: str, ip_address: str) -> int:
    now=datetime.now(timezone.utc)
    window_start=now-timedelta(minutes=LOGIN_WINDOW_MINUTES)
    with get_db() as db:
        row=db.execute("SELECT * FROM login_attempts WHERE identifier=? AND ip_address=?",(identifier,ip_address)).fetchone()
        if not row or not row['first_failed_at'] or datetime.fromisoformat(row['first_failed_at']).astimezone(timezone.utc)<window_start:
            count=1; first=now.isoformat()
        else:
            count=int(row['failed_count'])+1; first=row['first_failed_at']
        locked_until=(now+timedelta(minutes=LOGIN_LOCK_MINUTES)).isoformat() if count>=LOGIN_MAX_ATTEMPTS else None
        db.execute(
            """INSERT INTO login_attempts(identifier,ip_address,failed_count,first_failed_at,last_failed_at,locked_until)
            VALUES(?,?,?,?,?,?) ON CONFLICT(identifier,ip_address) DO UPDATE SET
            failed_count=excluded.failed_count,first_failed_at=excluded.first_failed_at,
            last_failed_at=excluded.last_failed_at,locked_until=excluded.locked_until""",
            (identifier,ip_address,count,first,now.isoformat(),locked_until),
        )
    audit(None,'login.failed',{'identifier':identifier,'ip':ip_address,'failed_count':count})
    return count


def _clear_login_failures(identifier: str, ip_address: str) -> None:
    with get_db() as db:
        db.execute("DELETE FROM login_attempts WHERE identifier=? AND ip_address=?",(identifier,ip_address))


@app.post('/api/v1/auth/login')
def login(data: LoginInput, response: Response, request: Request) -> dict[str, Any]:
    identifier=data.identifier.strip().lower()
    ip_address=_request_ip(request)
    locked=_login_lock(identifier,ip_address)
    now=datetime.now(timezone.utc)
    if locked and locked>now:
        seconds=max(1,int((locked-now).total_seconds()))
        raise HTTPException(status_code=429,detail=f'ورود موقتاً قفل شده است. {seconds} ثانیه دیگر تلاش کنید.')
    with get_db() as db:
        row=db.execute("SELECT * FROM users WHERE lower(username)=? OR lower(email)=?",(identifier,identifier)).fetchone()
    if not row or not row['is_active'] or not verify_password(data.password,row['password_hash'],row['salt']):
        count=_record_login_failure(identifier,ip_address)
        if count>=LOGIN_MAX_ATTEMPTS:
            raise HTTPException(status_code=429,detail=f'تعداد تلاش ناموفق زیاد است. حساب ورود برای {LOGIN_LOCK_MINUTES} دقیقه قفل شد.')
        raise HTTPException(status_code=401,detail='نام کاربری یا رمز عبور نادرست است.')
    _clear_login_failures(identifier,ip_address)
    token=create_token(row['id'],row['role'])
    response.set_cookie('barsan_token',token,httponly=True,secure=COOKIE_SECURE,samesite='strict',max_age=JWT_EXPIRE_MINUTES*60,path='/')
    with get_db() as db:
        db.execute("UPDATE users SET last_login_at=? WHERE id=?",(now_iso(),row['id']))
    audit(row['id'],'user.login',{'username':row['username'],'ip':ip_address})
    return {'user':{'id':row['id'],'username':row['username'],'email':row['email'],'name':row['name'],'role':row['role'],'is_owner':bool(row['is_owner']),'department':row['department'],'question_limit':row['question_limit'],'questions_used':row['questions_used'],'daily_question_limit':row['daily_question_limit'],'daily_questions_used':row['daily_questions_used'],'monthly_question_limit':row['monthly_question_limit'],'monthly_questions_used':row['monthly_questions_used']}}


@app.post('/api/v1/auth/logout')
def logout(response: Response) -> dict[str,bool]:
    response.delete_cookie('barsan_token',path='/')
    return {'ok':True}


@app.get('/api/v1/auth/me')
def me(user: dict[str, Any] = Depends(current_user)) -> dict[str, Any]:
    return user




def _anonymous_rate_identity(prefix: str, request: Request, external_id: str | None = None) -> str:
    """Bind anonymous limits to network/browser signals so rotating a client ID cannot bypass limits."""
    raw = "|".join((prefix, _request_ip(request), request.headers.get("user-agent", "")[:240], str(external_id or "")[:240]))
    key = JWT_SECRET.encode("utf-8") if JWT_SECRET else b"barsan-rate-key"
    digest = hmac.new(key, raw.encode("utf-8"), hashlib.sha256).hexdigest()
    return f"{prefix}:{digest}"


@app.post('/api/v1/chat')
async def chat(data: ChatInput, user: dict[str, Any] = Depends(current_user)) -> dict[str, Any]:
    return await process_chat(message=data.message, conversation_id=data.conversation_id, user=user, external_user_id=None, integration=False, rate_identity=f"user:{user['id']}")


@app.post('/api/v1/guest/chat')
async def guest_chat(data: GuestChatInput, request: Request) -> dict[str, Any]:
    if not GUEST_CHAT_ENABLED:
        raise HTTPException(status_code=403, detail='چت مهمان غیرفعال است.')
    identity=_anonymous_rate_identity('guest',request,None)
    return await process_chat(message=data.message, conversation_id=data.conversation_id, user=None, external_user_id=data.external_user_id, integration=True, rate_identity=identity, rate_per_minute=GUEST_REQUESTS_PER_MINUTE, rate_daily=GUEST_DAILY_LIMIT, rate_monthly=GUEST_MONTHLY_LIMIT)


@app.post('/api/v1/integration/chat')
async def integration_chat(data: IntegrationChatInput, request: Request, x_api_key: str | None = Header(default=None)) -> dict[str, Any]:
    client_name = validate_integration_key(x_api_key)
    external=f'{client_name}:{data.external_user_id}'
    identity=_anonymous_rate_identity(f'integration:{client_name}',request,None)
    result = await process_chat(message=data.message, conversation_id=data.conversation_id, user=None, external_user_id=external, integration=True, rate_identity=identity, rate_per_minute=REQUESTS_PER_MINUTE, rate_daily=INTEGRATION_DAILY_LIMIT, rate_monthly=0)
    result['client'] = client_name
    return result


@app.post('/api/v1/routing/search')
async def routing_search(data: LocationSearchInput, user: dict[str, Any] = Depends(current_user)) -> dict[str, Any]:
    enforce_rate_limit(f"routing:{user['id']}",per_minute=REQUESTS_PER_MINUTE)
    started=time.perf_counter()
    result=await resolve_location_query(data.query,data.city or '',data.province or '')
    audit(user['id'],'location.searched',{
        'query':extract_location_query(data.query)[:300],'result_count':len(result.get('items') or []),
        'cached':bool(result.get('cached')),'provider_calls':int(result.get('provider_calls') or 0),
    })
    return {**result,'response_ms':int((time.perf_counter()-started)*1000)}


@app.get('/api/v1/conversations')
def my_conversations(user: dict[str, Any] = Depends(current_user)) -> list[dict[str, Any]]:
    with get_db() as db:
        rows = db.execute("SELECT id, title, created_at, updated_at FROM conversations WHERE user_id = ? ORDER BY updated_at DESC LIMIT 60", (user['id'],)).fetchall()
    return [dict(r) for r in rows]


@app.get('/api/v1/conversations/{conversation_id}/messages')
def my_messages(conversation_id: str, user: dict[str, Any] = Depends(current_user)) -> list[dict[str, Any]]:
    ensure_conversation_access(conversation_id, user)
    with get_db() as db:
        rows = db.execute("SELECT id, role, content, sources_json, model, response_ms, status, prompt_tokens, output_tokens, total_tokens, api_slot, model_route, estimated_cost, confidence_score, created_at FROM messages WHERE conversation_id = ? ORDER BY created_at ASC", (conversation_id,)).fetchall()
    result=[]
    for row in rows:
        item=dict(row)
        try:
            sources=json.loads(item.get('sources_json') or '[]')
        except (TypeError, json.JSONDecodeError):
            sources=[]
        item['sources']=sources
        if item.get('role')=='assistant':
            item.update(response_section_details(item.get('status'),item.get('model'),sources,item.get('total_tokens') or 0))
        result.append(item)
    return result


def _question_for_assistant_message(message_id: str) -> str | None:
    with get_db() as db:
        row=db.execute(
            """SELECT q.content FROM messages a JOIN messages q
                 ON q.conversation_id=a.conversation_id AND q.role='user'
               WHERE a.id=? AND q.created_at<=a.created_at
               ORDER BY q.created_at DESC,q.id DESC LIMIT 1""",
            (message_id,),
        ).fetchone()
    return str(row['content']) if row else None


def _review_cache_for_message(message_id: str, rating: str, reviewer: dict[str,Any]) -> dict[str,int]:
    question=_question_for_assistant_message(message_id)
    if not question:
        return {'deleted':0,'promoted':0}
    normalized=canonical_question_for_cache(question)
    if not normalized:
        return {'deleted':0,'promoted':0}
    deleted=promoted=0
    with get_db() as db:
        if rating in {'wrong','wrong_source','incomplete'}:
            cur=db.execute("DELETE FROM answer_cache WHERE normalized_question=?",(normalized,))
            deleted=int(cur.rowcount or 0)
        elif rating=='correct' and reviewer.get('role') in {'manager','admin'}:
            cur=db.execute(
                """UPDATE answer_cache SET cache_tier='approved',expires_at=NULL,approved_by=?
                   WHERE normalized_question=? AND cache_tier='temporary'""",
                (reviewer['id'],normalized),
            )
            promoted=int(cur.rowcount or 0)
    if deleted or promoted:
        _HOT_ANSWER_CACHE.clear()
    return {'deleted':deleted,'promoted':promoted}


@app.post('/api/v1/messages/{message_id}/feedback')
def submit_answer_feedback(message_id: str, data: FeedbackInput, user: dict[str,Any]=Depends(current_user)) -> dict[str,Any]:
    allowed={'correct','incomplete','wrong','wrong_source','more_detail'}
    if data.rating not in allowed:
        raise HTTPException(status_code=400,detail='نوع بازخورد معتبر نیست.')
    with get_db() as db:
        row=db.execute("""SELECT m.id,m.role,c.user_id FROM messages m JOIN conversations c ON c.id=m.conversation_id WHERE m.id=?""",(message_id,)).fetchone()
        if not row or row['role']!='assistant':
            raise HTTPException(status_code=404,detail='پاسخ پیدا نشد.')
        if user['role']=='user' and int(row['user_id'] or 0)!=int(user['id']):
            raise HTTPException(status_code=403,detail='به این پاسخ دسترسی ندارید.')
        ts=now_iso()
        db.execute("""INSERT INTO answer_feedback(message_id,user_id,rating,note,created_at,updated_at)
            VALUES(?,?,?,?,?,?) ON CONFLICT(message_id,user_id) DO UPDATE SET rating=excluded.rating,note=excluded.note,updated_at=excluded.updated_at""",
            (message_id,user['id'],data.rating,(data.note or '').strip() or None,ts,ts))
    cache_action=_review_cache_for_message(message_id,data.rating,user)
    audit(user['id'],'answer.feedback',{'message_id':message_id,'rating':data.rating,'cache_action':cache_action})
    if data.rating in {'wrong','wrong_source','incomplete'}:
        notify_admin('answer_quality','یک پاسخ نیازمند بررسی مدیر است',{'message_id':message_id,'rating':data.rating,'note':data.note,'cache_invalidated':cache_action['deleted']},'warning')
    return {'ok':True,'rating':data.rating,'cache_action':cache_action}


@app.post('/api/v1/admin/users')
def create_user(data: CreateUserInput, admin: dict[str,Any]=Depends(require_roles('admin'))):
    if data.role not in {'user','manager','admin'}:
        raise HTTPException(status_code=400,detail='نقش نامعتبر است.')
    if data.role=='admin' and not admin.get('is_owner'):
        raise HTTPException(status_code=403,detail='فقط ادمین اصلی می‌تواند ادمین جدید ایجاد کند.')
    username=data.username.strip().lower()
    if not re.fullmatch(r'[a-z0-9_.-]{3,50}',username):
        raise HTTPException(status_code=400,detail='نام کاربری فقط شامل حروف انگلیسی، عدد و _-. باشد.')
    password_hash,salt=hash_password(data.password)
    try:
        with get_db() as db:
            cur=db.execute(
                """INSERT INTO users(username,email,name,password_hash,salt,role,is_active,is_owner,department,
                    question_limit,questions_used,daily_question_limit,daily_questions_used,daily_quota_date,
                    monthly_question_limit,monthly_questions_used,monthly_quota_month,created_by,created_at)
                    VALUES(?,?,?,?,?,?,1,0,?,?,0,?,0,?,?,0,?,?,?)""",
                (username,str(data.email).lower() if data.email else None,data.name.strip(),password_hash,salt,data.role,
                 (data.department or '').strip() or None,data.question_limit,data.daily_question_limit,_quota_period_keys()[0],
                 data.monthly_question_limit,_quota_period_keys()[1],admin['id'],now_iso()),
            )
            user_id=cur.lastrowid
    except sqlite3.IntegrityError as exc:
        raise HTTPException(status_code=409,detail='نام کاربری یا ایمیل تکراری است.') from exc
    audit(admin['id'],'user.created',{'user_id':user_id,'username':username,'role':data.role,'question_limit':data.question_limit,'daily_question_limit':data.daily_question_limit,'monthly_question_limit':data.monthly_question_limit,'department':data.department})
    notify_admin('user_created','حساب سازمانی جدید ایجاد شد',{'user_id':user_id,'username':username,'role':data.role,'question_limit':data.question_limit,'daily_question_limit':data.daily_question_limit,'monthly_question_limit':data.monthly_question_limit})
    return {'id':user_id,'username':username,'email':str(data.email).lower() if data.email else None,'name':data.name.strip(),'role':data.role,'department':(data.department or '').strip() or None,'is_active':True,'is_owner':False,'question_limit':data.question_limit,'questions_used':0,'daily_question_limit':data.daily_question_limit,'daily_questions_used':0,'monthly_question_limit':data.monthly_question_limit,'monthly_questions_used':0}


@app.get('/api/v1/admin/users')
def list_users(admin: dict[str,Any]=Depends(require_roles('admin'))):
    with get_db() as db:
        rows=db.execute("SELECT id,username,email,name,role,is_active,is_owner,department,question_limit,questions_used,daily_question_limit,daily_questions_used,daily_quota_date,monthly_question_limit,monthly_questions_used,monthly_quota_month,created_at,last_login_at FROM users ORDER BY is_owner DESC,created_at DESC").fetchall()
    return [dict(r) for r in rows]


@app.patch('/api/v1/admin/users/{user_id}')
def update_user(user_id:int,data:UpdateUserInput,admin:dict[str,Any]=Depends(require_roles('admin'))):
    with get_db() as db:
        row=db.execute("SELECT * FROM users WHERE id=?",(user_id,)).fetchone()
        if not row: raise HTTPException(status_code=404,detail='کاربر پیدا نشد.')
        target=dict(row)
        if target.get('is_owner'):
            if admin['id']!=user_id:
                raise HTTPException(status_code=403,detail='ادمین اصلی قابل تنزل، غیرفعال‌سازی یا ویرایش توسط دیگران نیست.')
            if data.role not in (None,'admin') or data.is_active is False:
                raise HTTPException(status_code=400,detail='ادمین اصلی باید فعال و دارای نقش admin باقی بماند.')
        elif target['role']=='admin' and not admin.get('is_owner'):
            raise HTTPException(status_code=403,detail='ویرایش حساب ادمین فقط توسط ادمین اصلی مجاز است.')
        role=data.role if data.role is not None else target['role']
        if role not in {'user','manager','admin'}: raise HTTPException(status_code=400,detail='نقش نامعتبر است.')
        if role=='admin' and not admin.get('is_owner'): raise HTTPException(status_code=403,detail='فقط ادمین اصلی می‌تواند نقش admin بدهد.')
        if user_id==admin['id'] and (role!='admin' or data.is_active is False):
            raise HTTPException(status_code=400,detail='نمی‌توانید حساب فعال خودتان را تنزل یا غیرفعال کنید.')
        is_active=int(data.is_active) if data.is_active is not None else target['is_active']
        password_hash,salt=target['password_hash'],target['salt']
        if data.password: password_hash,salt=hash_password(data.password)
        question_limit = data.question_limit if data.set_question_limit else target.get('question_limit')
        daily_limit = data.daily_question_limit if data.set_daily_question_limit else target.get('daily_question_limit')
        monthly_limit = data.monthly_question_limit if data.set_monthly_question_limit else target.get('monthly_question_limit')
        department = ((data.department or '').strip() or None) if data.set_department else target.get('department')
        questions_used = 0 if data.reset_questions_used else int(target.get('questions_used') or 0)
        daily_used = 0 if data.reset_daily_questions_used else int(target.get('daily_questions_used') or 0)
        monthly_used = 0 if data.reset_monthly_questions_used else int(target.get('monthly_questions_used') or 0)
        day_key,month_key=_quota_period_keys()
        db.execute("""UPDATE users SET role=?,is_active=?,password_hash=?,salt=?,department=?,question_limit=?,questions_used=?,
            daily_question_limit=?,daily_questions_used=?,daily_quota_date=?,monthly_question_limit=?,monthly_questions_used=?,monthly_quota_month=? WHERE id=?""",
            (role,is_active,password_hash,salt,department,question_limit,questions_used,daily_limit,daily_used,day_key,monthly_limit,monthly_used,month_key,user_id))
    audit(admin['id'],'user.updated',{'user_id':user_id,'role':role,'is_active':bool(is_active),'password_reset':bool(data.password),'department':department,'question_limit':question_limit,'daily_question_limit':daily_limit,'monthly_question_limit':monthly_limit,'questions_used_reset':data.reset_questions_used})
    return {'ok':True,'department':department,'question_limit':question_limit,'questions_used':questions_used,'daily_question_limit':daily_limit,'daily_questions_used':daily_used,'monthly_question_limit':monthly_limit,'monthly_questions_used':monthly_used}


def _create_document_record(
    *,
    filename: str,
    stored_path: Path,
    content_type: str | None,
    visibility: str,
    admin_id: int,
) -> tuple[str, str]:
    document_id=str(uuid.uuid4());job_id=str(uuid.uuid4())
    suffix=stored_path.suffix.lower()
    final_path=UPLOAD_DIR/f'{document_id}{suffix}'
    if stored_path.resolve()!=final_path.resolve():
        final_path.parent.mkdir(parents=True,exist_ok=True)
        shutil.move(str(stored_path),str(final_path))
    with get_db() as db:
        db.execute("""INSERT INTO documents(id,filename,stored_path,mime_type,visibility,status,character_count,chunk_count,version,created_by,created_at)
            VALUES(?,?,?,?,?,'processing',0,0,1,?,?)""",(document_id,filename,str(final_path),content_type,visibility,admin_id,now_iso()))
        db.execute("INSERT INTO document_jobs(id,document_id,status,progress,phase,created_by,created_at,updated_at) VALUES(?,?,'queued',5,'فایل دریافت شد',?,?,?)",(job_id,document_id,admin_id,now_iso(),now_iso()))
    return document_id,job_id


async def _stream_upload_to_path(file: UploadFile, destination: Path, max_bytes: int) -> int:
    total=0
    destination.parent.mkdir(parents=True,exist_ok=True)
    try:
        with destination.open('wb') as out:
            while True:
                chunk=await file.read(1024*1024)
                if not chunk: break
                total+=len(chunk)
                if total>max_bytes:
                    raise HTTPException(status_code=413,detail=f'حجم فایل باید حداکثر {MAX_UPLOAD_MB} مگابایت باشد.')
                out.write(chunk)
        if total<=0:
            raise HTTPException(status_code=400,detail='فایل خالی است.')
        return total
    except Exception:
        destination.unlink(missing_ok=True)
        raise


def _upload_session_paths(upload_id: str) -> tuple[Path,Path,Path]:
    if not re.fullmatch(r'[a-f0-9]{32}',upload_id):
        raise HTTPException(status_code=400,detail='شناسه آپلود معتبر نیست.')
    root=UPLOAD_SESSION_DIR/upload_id
    return root,root/'meta.json',root/'payload.part'


def _write_upload_meta(path: Path, meta: dict[str,Any]) -> None:
    tmp=path.with_suffix('.tmp')
    tmp.write_text(json.dumps(meta,ensure_ascii=False),encoding='utf-8')
    tmp.replace(path)


def _read_upload_meta(upload_id: str, admin_id: int) -> tuple[dict[str,Any],Path,Path,Path]:
    root,meta_path,part_path=_upload_session_paths(upload_id)
    if not meta_path.exists():
        raise HTTPException(status_code=404,detail='جلسه آپلود پیدا نشد یا منقضی شده است.')
    try: meta=json.loads(meta_path.read_text(encoding='utf-8'))
    except Exception as exc: raise HTTPException(status_code=500,detail='اطلاعات جلسه آپلود خراب است.') from exc
    if int(meta.get('admin_id') or 0)!=int(admin_id):
        raise HTTPException(status_code=403,detail='به این جلسه آپلود دسترسی ندارید.')
    if part_path.exists():
        actual=part_path.stat().st_size;recorded=int(meta.get('received_bytes') or 0);chunk_bytes=int(meta.get('chunk_bytes') or UPLOAD_CHUNK_BYTES);total=int(meta.get('size_bytes') or 0)
        if actual!=recorded:
            if 0<=actual<=total and (actual==total or actual%chunk_bytes==0):
                meta['received_bytes']=actual;meta['next_index']=math.ceil(actual/chunk_bytes) if actual else 0;meta['updated_at']=now_iso();_write_upload_meta(meta_path,meta)
            else:
                safe=max(0,min(recorded,total));
                with part_path.open('r+b') as handle: handle.truncate(safe)
    return meta,root,meta_path,part_path


def _cleanup_expired_upload_sessions() -> None:
    cutoff=time.time()-UPLOAD_SESSION_TTL_HOURS*3600
    if not UPLOAD_SESSION_DIR.exists(): return
    for root in UPLOAD_SESSION_DIR.iterdir():
        try:
            if root.stat().st_mtime<cutoff:
                if root.is_dir(): shutil.rmtree(root,ignore_errors=True)
                else: root.unlink(missing_ok=True)
        except OSError: pass


def _extract_google_doc_id(raw_url: str) -> str:
    parsed=urlparse(raw_url.strip())
    host=(parsed.hostname or '').lower()
    if host not in {'docs.google.com','www.docs.google.com'}:
        raise HTTPException(status_code=400,detail='فقط لینک معتبر Google Docs پذیرفته می‌شود.')
    match=re.search(r'/document/(?:u/\d+/)?d/([a-zA-Z0-9_-]+)',parsed.path)
    if not match:
        raise HTTPException(status_code=400,detail='شناسه سند از لینک Google Docs پیدا نشد.')
    return match.group(1)


def _process_document_job(job_id: str, document_id: str) -> None:
    try:
        with get_db() as db:
            doc=db.execute("SELECT * FROM documents WHERE id=?",(document_id,)).fetchone()
            if not doc: raise RuntimeError('سند پیدا نشد.')
            db.execute("UPDATE document_jobs SET status='processing',progress=20,phase='استخراج متن',updated_at=? WHERE id=?",(now_iso(),job_id))
        path=Path(doc['stored_path'])
        def update_extract_progress(progress: int, phase: str) -> None:
            with get_db() as progress_db:
                progress_db.execute("UPDATE document_jobs SET progress=?,phase=?,updated_at=? WHERE id=?",(max(20,min(50,int(progress))),phase,now_iso(),job_id))
        text=extract_text_from_path(doc['filename'],path,update_extract_progress).strip()
        parts=chunk_text(text)
        if not parts: raise RuntimeError('قطعه دانشی ساخته نشد.')
        with get_db() as db:
            db.execute("UPDATE document_jobs SET progress=55,phase='ساخت ایندکس واژگانی',updated_at=? WHERE id=?",(now_iso(),job_id))
            db.execute("DELETE FROM chunks WHERE document_id=?",(document_id,))
            db.execute("DELETE FROM chunks_fts WHERE document_id=?",(document_id,))
            db.executemany("INSERT INTO chunks(document_id,chunk_index,content) VALUES(?,?,?)",[(document_id,i,c) for i,c in enumerate(parts)])
            db.executemany("INSERT INTO chunks_fts(content,file_name,visibility,document_id,chunk_index) VALUES(?,?,?,?,?)",[(c,doc['filename'],doc['visibility'],document_id,i) for i,c in enumerate(parts)])
            db.execute("UPDATE document_jobs SET progress=78,phase='ساخت ایندکس معنایی',updated_at=? WHERE id=?",(now_iso(),job_id))
            index_semantic_chunks(db,document_id,parts)
            db.execute("UPDATE documents SET status='ready',character_count=?,chunk_count=? WHERE id=?",(len(text),len(parts),document_id))
            db.execute("UPDATE document_jobs SET status='ready',progress=100,phase='کامل',error=NULL,updated_at=? WHERE id=?",(now_iso(),job_id))
        notify_admin('document_ready','منبع جدید آماده جست‌وجو شد',{'document_id':document_id,'filename':doc['filename'],'chunks':len(parts)},'success')
    except Exception as exc:
        error=sanitize_answer_text(str(exc))[:700]
        with get_db() as db:
            db.execute("UPDATE documents SET status='error' WHERE id=?",(document_id,))
            db.execute("UPDATE document_jobs SET status='error',progress=100,phase='خطا',error=?,updated_at=? WHERE id=?",(error,now_iso(),job_id))
        notify_admin('document_error','پردازش منبع ناموفق بود',{'document_id':document_id,'error':error},'danger')


@app.post('/api/v1/admin/documents')
async def upload_document(background_tasks: BackgroundTasks, file: UploadFile = File(...), visibility: str = Form('public'), admin: dict[str, Any] = Depends(require_roles('admin'))):
    if visibility not in {'public','authenticated','internal'}:
        raise HTTPException(status_code=400,detail='سطح دسترسی نامعتبر است.')
    filename=Path(file.filename or 'resource.txt').name
    suffix=Path(filename).suffix.lower()
    if suffix not in DOCUMENT_SUFFIXES:
        raise HTTPException(status_code=400,detail='فرمت فایل پشتیبانی نمی‌شود.')
    temp_path=UPLOAD_SESSION_DIR/f'direct-{uuid.uuid4().hex}{suffix}'
    size_bytes=await _stream_upload_to_path(file,temp_path,MAX_UPLOAD_MB*1024*1024)
    try:
        document_id,job_id=_create_document_record(filename=filename,stored_path=temp_path,content_type=file.content_type,visibility=visibility,admin_id=admin['id'])
    except Exception:
        temp_path.unlink(missing_ok=True);raise
    audit(admin['id'],'document.uploaded',{'document_id':document_id,'job_id':job_id,'name':filename,'status':'processing','access_scope':visibility,'size_bytes':size_bytes,'mode':'stream'})
    if BACKGROUND_DOCUMENT_PROCESSING:
        background_tasks.add_task(_process_document_job,job_id,document_id)
        return {'id':document_id,'job_id':job_id,'filename':filename,'visibility':visibility,'size_kb':round(size_bytes/1024,1),'status':'processing','progress':5}
    _process_document_job(job_id,document_id)
    with get_db() as db: job=dict(db.execute('SELECT * FROM document_jobs WHERE id=?',(job_id,)).fetchone())
    if job['status']=='error': raise HTTPException(status_code=400,detail=job['error'])
    with get_db() as db: doc=dict(db.execute('SELECT * FROM documents WHERE id=?',(document_id,)).fetchone())
    return {'id':document_id,'job_id':job_id,'filename':filename,'visibility':visibility,'chunks':doc['chunk_count'],'characters':doc['character_count'],'size_kb':round(size_bytes/1024,1),'status':'ready','progress':100}


@app.get('/api/v1/admin/upload-config')
def upload_config(admin: dict[str,Any]=Depends(require_roles('admin','manager'))) -> dict[str,Any]:
    return {'max_upload_mb':MAX_UPLOAD_MB,'chunk_mb':UPLOAD_CHUNK_MB,'session_ttl_hours':UPLOAD_SESSION_TTL_HOURS,'google_doc_max_mb':GOOGLE_DOC_MAX_MB}


@app.post('/api/v1/admin/upload-sessions')
def start_upload_session(data: UploadSessionStartInput, admin: dict[str,Any]=Depends(require_roles('admin'))) -> dict[str,Any]:
    _cleanup_expired_upload_sessions()
    filename=Path(data.filename).name
    suffix=Path(filename).suffix.lower()
    if suffix not in DOCUMENT_SUFFIXES:
        raise HTTPException(status_code=400,detail='فرمت فایل پشتیبانی نمی‌شود.')
    if data.visibility not in {'public','authenticated','internal'}:
        raise HTTPException(status_code=400,detail='سطح دسترسی نامعتبر است.')
    if data.size_bytes>MAX_UPLOAD_MB*1024*1024:
        raise HTTPException(status_code=413,detail=f'حجم فایل باید حداکثر {MAX_UPLOAD_MB} مگابایت باشد.')
    upload_id=uuid.uuid4().hex
    root,meta_path,part_path=_upload_session_paths(upload_id)
    root.mkdir(parents=True,exist_ok=False)
    meta={'upload_id':upload_id,'filename':filename,'suffix':suffix,'size_bytes':int(data.size_bytes),'received_bytes':0,'next_index':0,
          'chunk_bytes':UPLOAD_CHUNK_BYTES,'visibility':data.visibility,'content_type':data.content_type or 'application/octet-stream',
          'admin_id':admin['id'],'created_at':now_iso(),'updated_at':now_iso(),'status':'uploading'}
    _write_upload_meta(meta_path,meta);part_path.touch()
    return {'upload_id':upload_id,'chunk_bytes':UPLOAD_CHUNK_BYTES,'next_index':0,'received_bytes':0,'size_bytes':data.size_bytes,'status':'uploading'}


@app.get('/api/v1/admin/upload-sessions/{upload_id}')
def upload_session_status(upload_id: str, admin: dict[str,Any]=Depends(require_roles('admin'))) -> dict[str,Any]:
    meta,_,_,_=_read_upload_meta(upload_id,admin['id'])
    return {k:meta.get(k) for k in ('upload_id','filename','size_bytes','received_bytes','next_index','chunk_bytes','status','updated_at')}


@app.post('/api/v1/admin/upload-sessions/{upload_id}/chunks/{chunk_index}')
async def upload_session_chunk(upload_id: str, chunk_index: int, file: UploadFile=File(...), admin: dict[str,Any]=Depends(require_roles('admin'))) -> dict[str,Any]:
    payload=await file.read(UPLOAD_CHUNK_BYTES+1024)
    if not payload: raise HTTPException(status_code=400,detail='قطعه آپلود خالی است.')
    if len(payload)>UPLOAD_CHUNK_BYTES:
        raise HTTPException(status_code=413,detail=f'هر قطعه باید حداکثر {UPLOAD_CHUNK_MB} مگابایت باشد.')
    lock=_UPLOAD_SESSION_LOCKS.setdefault(upload_id,threading.Lock())
    with lock:
        meta,_,meta_path,part_path=_read_upload_meta(upload_id,admin['id'])
        expected=int(meta.get('next_index') or 0)
        if chunk_index<expected:
            return {'ok':True,'duplicate':True,'next_index':expected,'received_bytes':int(meta.get('received_bytes') or 0)}
        if chunk_index!=expected:
            raise HTTPException(status_code=409,detail=f'ترتیب قطعه صحیح نیست؛ قطعه مورد انتظار {expected} است.')
        received=int(meta.get('received_bytes') or 0)
        if received+len(payload)>int(meta['size_bytes']):
            raise HTTPException(status_code=400,detail='حجم قطعات از حجم فایل اصلی بیشتر شد.')
        with part_path.open('ab') as out:
            out.write(payload);out.flush();os.fsync(out.fileno())
        meta['received_bytes']=received+len(payload);meta['next_index']=expected+1;meta['updated_at']=now_iso()
        _write_upload_meta(meta_path,meta)
        return {'ok':True,'next_index':meta['next_index'],'received_bytes':meta['received_bytes'],'size_bytes':meta['size_bytes']}


@app.post('/api/v1/admin/upload-sessions/{upload_id}/complete')
def complete_upload_session(upload_id: str, background_tasks: BackgroundTasks, admin: dict[str,Any]=Depends(require_roles('admin'))) -> dict[str,Any]:
    lock=_UPLOAD_SESSION_LOCKS.setdefault(upload_id,threading.Lock())
    with lock:
        meta,root,meta_path,part_path=_read_upload_meta(upload_id,admin['id'])
        expected=int(meta['size_bytes']);actual=part_path.stat().st_size if part_path.exists() else 0
        if actual!=expected or int(meta.get('received_bytes') or 0)!=expected:
            raise HTTPException(status_code=409,detail=f'آپلود هنوز کامل نیست؛ {actual} از {expected} بایت دریافت شده است.')
        meta['status']='finalizing';meta['updated_at']=now_iso();_write_upload_meta(meta_path,meta)
        temp_final=root/f"complete{meta['suffix']}";part_path.replace(temp_final)
        try:
            document_id,job_id=_create_document_record(filename=meta['filename'],stored_path=temp_final,content_type=meta.get('content_type'),visibility=meta['visibility'],admin_id=admin['id'])
        except Exception:
            if temp_final.exists(): temp_final.replace(part_path)
            raise
        shutil.rmtree(root,ignore_errors=True)
    _UPLOAD_SESSION_LOCKS.pop(upload_id,None)
    audit(admin['id'],'document.uploaded',{'document_id':document_id,'job_id':job_id,'name':meta['filename'],'status':'processing','access_scope':meta['visibility'],'size_bytes':expected,'mode':'chunked'})
    if BACKGROUND_DOCUMENT_PROCESSING: background_tasks.add_task(_process_document_job,job_id,document_id)
    else: _process_document_job(job_id,document_id)
    return {'id':document_id,'job_id':job_id,'filename':meta['filename'],'visibility':meta['visibility'],'size_kb':round(expected/1024,1),'status':'processing' if BACKGROUND_DOCUMENT_PROCESSING else 'ready','progress':5 if BACKGROUND_DOCUMENT_PROCESSING else 100}


@app.post('/api/v1/admin/documents/google-doc')
async def import_google_doc(data: GoogleDocImportInput, background_tasks: BackgroundTasks, admin: dict[str,Any]=Depends(require_roles('admin'))) -> dict[str,Any]:
    if data.visibility not in {'public','authenticated','internal'}:
        raise HTTPException(status_code=400,detail='سطح دسترسی نامعتبر است.')
    doc_id=_extract_google_doc_id(data.url)
    export_url=f'https://docs.google.com/document/d/{doc_id}/export?format=docx'
    temp_path=UPLOAD_SESSION_DIR/f'gdoc-{uuid.uuid4().hex}.docx'
    client=_HTTP_CLIENT or httpx.AsyncClient(follow_redirects=True)
    owns_client=_HTTP_CLIENT is None
    total=0
    try:
        async with client.stream('GET',export_url,timeout=httpx.Timeout(120.0,connect=20.0)) as response:
            if response.status_code>=400:
                raise HTTPException(status_code=400,detail='Google Docs قابل دریافت نیست؛ دسترسی سند را روی «هرکس لینک را دارد» قرار دهید.')
            temp_path.parent.mkdir(parents=True,exist_ok=True)
            with temp_path.open('wb') as out:
                async for chunk in response.aiter_bytes(1024*1024):
                    total+=len(chunk)
                    if total>GOOGLE_DOC_MAX_MB*1024*1024:
                        raise HTTPException(status_code=413,detail=f'حجم Google Docs باید حداکثر {GOOGLE_DOC_MAX_MB} مگابایت باشد.')
                    out.write(chunk)
        with temp_path.open('rb') as probe:
            magic=probe.read(2)
        if total<4 or magic!=b'PK':
            raise HTTPException(status_code=400,detail='خروجی معتبر DOCX دریافت نشد؛ سند باید عمومی یا قابل مشاهده با لینک باشد.')
        filename=f'Google-Docs-{doc_id[:12]}.docx'
        document_id,job_id=_create_document_record(filename=filename,stored_path=temp_path,content_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document',visibility=data.visibility,admin_id=admin['id'])
        audit(admin['id'],'document.google_doc_imported',{'document_id':document_id,'job_id':job_id,'google_doc_id':doc_id,'size_bytes':total,'access_scope':data.visibility})
        if BACKGROUND_DOCUMENT_PROCESSING: background_tasks.add_task(_process_document_job,job_id,document_id)
        else: _process_document_job(job_id,document_id)
        return {'id':document_id,'job_id':job_id,'filename':filename,'visibility':data.visibility,'size_kb':round(total/1024,1),'status':'processing' if BACKGROUND_DOCUMENT_PROCESSING else 'ready','progress':5 if BACKGROUND_DOCUMENT_PROCESSING else 100}
    finally:
        if temp_path.exists(): temp_path.unlink(missing_ok=True)
        if owns_client: await client.aclose()


@app.get('/api/v1/admin/document-jobs/{job_id}')
def document_job_status(job_id: str, admin: dict[str,Any]=Depends(require_roles('admin','manager'))) -> dict[str,Any]:
    with get_db() as db:
        row=db.execute("""SELECT j.*,d.filename,d.character_count,d.chunk_count,d.visibility
            FROM document_jobs j JOIN documents d ON d.id=j.document_id WHERE j.id=?""",(job_id,)).fetchone()
    if not row: raise HTTPException(status_code=404,detail='وظیفه پردازش پیدا نشد.')
    return dict(row)


@app.get('/api/v1/admin/documents')
def list_documents(user: dict[str, Any] = Depends(require_roles('admin','manager'))):
    with get_db() as db:
        rows = db.execute("SELECT id, filename, visibility, version, status, chunk_count, character_count, created_at, round(character_count/1024.0,1) AS size_kb FROM documents ORDER BY created_at DESC").fetchall()
    return [dict(r) for r in rows]


@app.post('/api/v1/admin/documents/{document_id}/reindex')
def reindex_document(document_id: str, admin: dict[str, Any] = Depends(require_roles('admin'))):
    with get_db() as db:
        doc = db.execute("SELECT * FROM documents WHERE id = ?", (document_id,)).fetchone()
        if not doc:
            raise HTTPException(status_code=404, detail='فایل پیدا نشد.')
        path = Path(doc['stored_path'])
        if not path.exists():
            raise HTTPException(status_code=404, detail='فایل ذخیره‌شده پیدا نشد.')
        text = extract_text_from_path(doc['filename'], path).strip()
        parts = chunk_text(text)
        db.execute("DELETE FROM chunks WHERE document_id = ?", (document_id,))
        db.execute("DELETE FROM chunks_fts WHERE document_id = ?", (document_id,))
        db.executemany("INSERT INTO chunks(document_id, chunk_index, content) VALUES (?, ?, ?)", [(document_id, idx, content) for idx, content in enumerate(parts)])
        db.executemany("INSERT INTO chunks_fts(content, file_name, visibility, document_id, chunk_index) VALUES (?, ?, ?, ?, ?)", [(content, doc['filename'], doc['visibility'], document_id, idx) for idx, content in enumerate(parts)])
        index_semantic_chunks(db, document_id, parts)
        db.execute("UPDATE documents SET chunk_count = ?, character_count = ?, version = version + 1, status = 'ready' WHERE id = ?", (len(parts), len(text), document_id))
    audit(admin['id'], 'document.reindexed', {'document_id': document_id})
    return {'ok': True, 'chunks': len(parts)}


@app.post('/api/v1/admin/documents/reindex-all')
def reindex_all_documents(admin: dict[str, Any] = Depends(require_roles('admin'))):
    results: list[dict[str, Any]] = []
    with get_db() as db:
        documents = db.execute("SELECT * FROM documents ORDER BY created_at ASC").fetchall()
        for doc in documents:
            path = Path(doc['stored_path'])
            if not path.exists():
                db.execute("UPDATE documents SET status='missing' WHERE id=?", (doc['id'],))
                results.append({'id': doc['id'], 'filename': doc['filename'], 'ok': False, 'error': 'فایل ذخیره‌شده پیدا نشد.'})
                continue
            try:
                text = extract_text_from_path(doc['filename'], path).strip()
                parts = chunk_text(text)
                if not parts:
                    raise ValueError('قطعه دانشی ساخته نشد.')
                db.execute("DELETE FROM chunks WHERE document_id = ?", (doc['id'],))
                db.execute("DELETE FROM chunks_fts WHERE document_id = ?", (doc['id'],))
                db.executemany("INSERT INTO chunks(document_id, chunk_index, content) VALUES (?, ?, ?)", [(doc['id'], idx, content) for idx, content in enumerate(parts)])
                db.executemany("INSERT INTO chunks_fts(content, file_name, visibility, document_id, chunk_index) VALUES (?, ?, ?, ?, ?)", [(content, doc['filename'], doc['visibility'], doc['id'], idx) for idx, content in enumerate(parts)])
                index_semantic_chunks(db, doc['id'], parts)
                db.execute("UPDATE documents SET chunk_count=?, character_count=?, version=version+1, status='ready' WHERE id=?", (len(parts), len(text), doc['id']))
                results.append({'id': doc['id'], 'filename': doc['filename'], 'ok': True, 'characters': len(text), 'chunks': len(parts)})
            except HTTPException as exc:
                db.execute("UPDATE documents SET status='error' WHERE id=?", (doc['id'],))
                results.append({'id': doc['id'], 'filename': doc['filename'], 'ok': False, 'error': str(exc.detail)})
            except Exception as exc:
                db.execute("UPDATE documents SET status='error' WHERE id=?", (doc['id'],))
                results.append({'id': doc['id'], 'filename': doc['filename'], 'ok': False, 'error': str(exc)[:300]})
    succeeded = sum(1 for item in results if item['ok'])
    failed = len(results) - succeeded
    audit(admin['id'], 'documents.reindexed_all', {'total': len(results), 'succeeded': succeeded, 'failed': failed})
    return {'ok': failed == 0, 'total': len(results), 'succeeded': succeeded, 'failed': failed, 'results': results}


@app.delete('/api/v1/admin/documents/{document_id}')
def delete_document(document_id: str, admin: dict[str, Any] = Depends(require_roles('admin'))):
    with get_db() as db:
        row = db.execute("SELECT stored_path FROM documents WHERE id = ?", (document_id,)).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail='فایل پیدا نشد.')
        db.execute("DELETE FROM chunks WHERE document_id = ?", (document_id,))
        db.execute("DELETE FROM chunks_fts WHERE document_id = ?", (document_id,))
        db.execute("DELETE FROM chunk_semantic_buckets WHERE document_id = ?", (document_id,))
        db.execute("DELETE FROM chunk_semantic WHERE document_id = ?", (document_id,))
        db.execute("DELETE FROM documents WHERE id = ?", (document_id,))
    Path(row['stored_path']).unlink(missing_ok=True)
    audit(admin['id'], 'document.deleted', {'document_id': document_id})
    return {'ok': True}


@app.get('/api/v1/admin/audit-logs')
def audit_logs(owner: dict[str,Any]=Depends(require_owner)):
    with get_db() as db:
        rows=db.execute("SELECT a.action,COALESCE(u.username,u.email,'-') actor,a.details,a.created_at FROM audit_logs a LEFT JOIN users u ON u.id=a.user_id ORDER BY a.id DESC LIMIT 1000").fetchall()
    return [dict(r) for r in rows]


@app.get('/api/v1/manager/dashboard')
def manager_dashboard(user: dict[str, Any] = Depends(require_roles('manager','admin'))):
    seven_days_ago = (datetime.now(timezone.utc) - timedelta(days=7)).isoformat()
    with get_db() as db:
        total_users = db.execute("SELECT COUNT(*) FROM users WHERE is_active = 1").fetchone()[0]
        questions_7d = db.execute("SELECT COUNT(*) FROM messages WHERE role='user' AND created_at >= ?", (seven_days_ago,)).fetchone()[0]
        unanswered_7d = db.execute("SELECT COUNT(*) FROM messages WHERE role='assistant' AND status IN ('knowledge_gap','unanswered','escalated') AND created_at >= ?", (seven_days_ago,)).fetchone()[0]
        ready_files = db.execute("SELECT COUNT(*) FROM documents WHERE status='ready'").fetchone()[0]
        escalations = db.execute("SELECT COUNT(*) FROM messages WHERE role='assistant' AND status='escalated' AND created_at >= ?", (seven_days_ago,)).fetchone()[0]
        useful_answers = db.execute("SELECT COUNT(*) FROM messages WHERE role='assistant' AND status IN ('faq_hit','cache_hit','training_answer','answered','self_analysis') AND created_at >= ?", (seven_days_ago,)).fetchone()[0]
        avg_ms = db.execute("SELECT COALESCE(AVG(response_ms), 0) FROM messages WHERE role='assistant' AND response_ms IS NOT NULL AND created_at >= ?", (seven_days_ago,)).fetchone()[0]
        turns_7d = db.execute("SELECT COUNT(*) FROM messages WHERE created_at >= ?", (seven_days_ago,)).fetchone()[0]
    return {
        'total_users': total_users,
        'questions_7d': questions_7d,
        'unanswered_7d': unanswered_7d,
        'ready_files': ready_files,
        'escalations': escalations,
        'useful_answers': useful_answers,
        'avg_response_ms': int(avg_ms or 0),
        'turns_7d': turns_7d,
    }


@app.get('/api/v1/manager/search-report')
def search_report(q:str|None=None,user:dict[str,Any]=Depends(require_roles('manager','admin'))) -> list[dict[str,Any]]:
    return _question_rows(q,None,None,100,0)


@app.get('/api/v1/manager/report.csv')
def search_report_csv(user:dict[str,Any]=Depends(require_roles('manager','admin'))):
    rows=_question_rows(None,None,None,EXPORT_ROW_LIMIT,0);out=io.StringIO();writer=csv.writer(out)
    writer.writerow(['user','question','answer','status','response_section','api_slot','model_route','confidence_score','prompt_tokens','output_tokens','total_tokens','estimated_cost','response_ms','created_at'])
    for r in rows:writer.writerow([r['requester'],r['question'],r['answer'],r['status'],r.get('response_section'),r.get('api_slot'),r.get('model_route'),r.get('confidence_score'),r['prompt_tokens'],r['output_tokens'],r['total_tokens'],r.get('estimated_cost',0),r['response_ms'],r['asked_at']])
    return StreamingResponse(iter([out.getvalue()]),media_type='text/csv; charset=utf-8',headers={'Content-Disposition':'attachment; filename=search-report.csv'})




# =============================================================================
# R13 RAILWAY BUILD FIX
# =============================================================================

MANAGER_TRAINING_REQUIRES_APPROVAL = _env_bool("MANAGER_TRAINING_REQUIRES_APPROVAL", True)
KNOWLEDGE_GAP_NOTIFY_THRESHOLD = max(1, _env_int("KNOWLEDGE_GAP_NOTIFY_THRESHOLD", 2))
TRAINING_RELEVANCE_MIN_SCORE = _env_float("TRAINING_RELEVANCE_MIN_SCORE", 0.08)
DIRECT_TRAINING_MIN_SCORE = _env_float("DIRECT_TRAINING_MIN_SCORE", 0.72)

_retrieve_document_chunks = retrieve


def _add_column_if_missing(db: sqlite3.Connection, table: str, column: str, definition: str) -> None:
    if column not in column_names(db, table):
        db.execute(f"ALTER TABLE {table} ADD COLUMN {column} {definition}")


def _safe_username(raw: str | None, user_id: int) -> str:
    base = normalize_text(raw or '').replace(' ', '_')
    base = re.sub(r'[^a-z0-9_.-]', '', base.lower())
    if len(base) < 3:
        base = f'user{user_id}'
    return base[:42]


def _deduplicate_usernames(db: sqlite3.Connection) -> None:
    rows = db.execute("SELECT id,username,email FROM users ORDER BY id").fetchall()
    used: set[str] = set()
    for row in rows:
        raw = row['username']
        if not raw and row['email'] and '@' in row['email']:
            raw = row['email'].split('@',1)[0]
        base = _safe_username(raw, row['id'])
        candidate = base
        suffix = 2
        while candidate.lower() in used:
            tail = f'_{suffix}'
            candidate = base[:50-len(tail)] + tail
            suffix += 1
        used.add(candidate.lower())
        if row['username'] != candidate:
            db.execute("UPDATE users SET username=? WHERE id=?", (candidate,row['id']))
    db.execute("DROP INDEX IF EXISTS uq_users_username_lower")
    db.execute("CREATE UNIQUE INDEX uq_users_username_lower ON users(lower(username)) WHERE username IS NOT NULL")


def ensure_schema() -> None:
    # Preflight old databases before base indexes are created.
    with get_db() as db:
        tables = {r[0] for r in db.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
        if 'users' in tables:
            _add_column_if_missing(db,'users','username','TEXT')
            _add_column_if_missing(db,'users','is_active','INTEGER NOT NULL DEFAULT 1')
            _add_column_if_missing(db,'users','is_owner','INTEGER NOT NULL DEFAULT 0')
            _add_column_if_missing(db,'users','created_by','INTEGER')
            _add_column_if_missing(db,'users','last_login_at','TEXT')
            _add_column_if_missing(db,'users','question_limit','INTEGER')
            _add_column_if_missing(db,'users','questions_used','INTEGER NOT NULL DEFAULT 0')
            _add_column_if_missing(db,'users','daily_question_limit','INTEGER')
            _add_column_if_missing(db,'users','monthly_question_limit','INTEGER')
            _add_column_if_missing(db,'users','daily_questions_used','INTEGER NOT NULL DEFAULT 0')
            _add_column_if_missing(db,'users','monthly_questions_used','INTEGER NOT NULL DEFAULT 0')
            _add_column_if_missing(db,'users','daily_quota_date','TEXT')
            _add_column_if_missing(db,'users','monthly_quota_month','TEXT')
            _add_column_if_missing(db,'users','department','TEXT')
        if 'documents' in tables:
            _add_column_if_missing(db,'documents','status',"TEXT NOT NULL DEFAULT 'ready'")
            _add_column_if_missing(db,'documents','chunk_count','INTEGER NOT NULL DEFAULT 0')
            _add_column_if_missing(db,'documents','version','INTEGER NOT NULL DEFAULT 1')
        if 'messages' in tables:
            _add_column_if_missing(db,'messages','response_ms','INTEGER')
            _add_column_if_missing(db,'messages','status',"TEXT NOT NULL DEFAULT 'answered'")
    _ensure_base_schema()
    with get_db() as db:
        _add_column_if_missing(db,'users','is_owner','INTEGER NOT NULL DEFAULT 0')
        _add_column_if_missing(db,'users','last_login_at','TEXT')
        _add_column_if_missing(db,'users','question_limit','INTEGER')
        _add_column_if_missing(db,'users','questions_used','INTEGER NOT NULL DEFAULT 0')
        _add_column_if_missing(db,'users','daily_question_limit','INTEGER')
        _add_column_if_missing(db,'users','monthly_question_limit','INTEGER')
        _add_column_if_missing(db,'users','daily_questions_used','INTEGER NOT NULL DEFAULT 0')
        _add_column_if_missing(db,'users','monthly_questions_used','INTEGER NOT NULL DEFAULT 0')
        _add_column_if_missing(db,'users','daily_quota_date','TEXT')
        _add_column_if_missing(db,'users','monthly_quota_month','TEXT')
        _add_column_if_missing(db,'users','department','TEXT')
        _add_column_if_missing(db,'messages','prompt_tokens','INTEGER NOT NULL DEFAULT 0')
        _add_column_if_missing(db,'messages','output_tokens','INTEGER NOT NULL DEFAULT 0')
        _add_column_if_missing(db,'messages','total_tokens','INTEGER NOT NULL DEFAULT 0')
        _add_column_if_missing(db,'messages','source_count','INTEGER NOT NULL DEFAULT 0')
        _add_column_if_missing(db,'messages','api_slot','INTEGER')
        _add_column_if_missing(db,'messages','model_route','TEXT')
        _add_column_if_missing(db,'messages','estimated_cost','REAL NOT NULL DEFAULT 0')
        _add_column_if_missing(db,'messages','confidence_score','REAL')

        db.executescript(
            """
            CREATE TABLE IF NOT EXISTS usage_events (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER,
                external_user_id TEXT,
                event_type TEXT NOT NULL,
                prompt_tokens INTEGER NOT NULL DEFAULT 0,
                output_tokens INTEGER NOT NULL DEFAULT 0,
                total_tokens INTEGER NOT NULL DEFAULT 0,
                model TEXT,
                response_ms INTEGER,
                created_at TEXT NOT NULL,
                FOREIGN KEY(user_id) REFERENCES users(id)
            );
            CREATE TABLE IF NOT EXISTS training_rules (
                id TEXT PRIMARY KEY,
                topic TEXT NOT NULL,
                topic_key TEXT NOT NULL,
                canonical_key TEXT,
                supersedes_id TEXT,
                instruction TEXT NOT NULL,
                answer TEXT NOT NULL,
                priority INTEGER NOT NULL DEFAULT 100,
                status TEXT NOT NULL DEFAULT 'pending' CHECK(status IN ('pending','active','rejected','superseded')),
                effective_from TEXT NOT NULL,
                expires_at TEXT,
                created_by INTEGER NOT NULL,
                approved_by INTEGER,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                FOREIGN KEY(created_by) REFERENCES users(id),
                FOREIGN KEY(approved_by) REFERENCES users(id),
                FOREIGN KEY(supersedes_id) REFERENCES training_rules(id)
            );
            CREATE VIRTUAL TABLE IF NOT EXISTS training_fts USING fts5(
                topic,instruction,answer,training_id UNINDEXED,tokenize='unicode61'
            );
            CREATE TABLE IF NOT EXISTS knowledge_gaps (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                normalized_question TEXT NOT NULL UNIQUE,
                sample_question TEXT NOT NULL,
                occurrence_count INTEGER NOT NULL DEFAULT 1,
                status TEXT NOT NULL DEFAULT 'open' CHECK(status IN ('open','in_training','resolved','ignored')),
                assigned_training_id TEXT,
                first_seen TEXT NOT NULL,last_seen TEXT NOT NULL,last_user_id INTEGER,
                FOREIGN KEY(last_user_id) REFERENCES users(id),
                FOREIGN KEY(assigned_training_id) REFERENCES training_rules(id)
            );
            CREATE TABLE IF NOT EXISTS faqs (
                id TEXT PRIMARY KEY,
                question TEXT NOT NULL,
                normalized_question TEXT NOT NULL UNIQUE,
                answer TEXT NOT NULL,
                aliases_json TEXT NOT NULL DEFAULT '[]',
                priority INTEGER NOT NULL DEFAULT 100,
                is_active INTEGER NOT NULL DEFAULT 1,
                created_by INTEGER NOT NULL,
                updated_by INTEGER NOT NULL,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                FOREIGN KEY(created_by) REFERENCES users(id),
                FOREIGN KEY(updated_by) REFERENCES users(id)
            );
            CREATE VIRTUAL TABLE IF NOT EXISTS faq_fts USING fts5(
                question,aliases,faq_id UNINDEXED,tokenize='unicode61'
            );
            CREATE TABLE IF NOT EXISTS answer_cache (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                normalized_question TEXT NOT NULL,
                sample_question TEXT NOT NULL,
                detail_mode INTEGER NOT NULL DEFAULT 0,
                access_scope TEXT NOT NULL,
                knowledge_signature TEXT NOT NULL,
                answer TEXT NOT NULL,
                sources_json TEXT NOT NULL DEFAULT '[]',
                model TEXT,
                hit_count INTEGER NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL,
                last_used_at TEXT NOT NULL,
                UNIQUE(normalized_question, detail_mode, access_scope, knowledge_signature)
            );
            CREATE TABLE IF NOT EXISTS location_cache (
                query_key TEXT PRIMARY KEY,
                normalized_query TEXT NOT NULL,
                result_json TEXT NOT NULL,
                hit_count INTEGER NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL,
                expires_at TEXT NOT NULL,
                last_used_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS math_templates (
                id TEXT PRIMARY KEY,
                training_id TEXT NOT NULL UNIQUE,
                name TEXT NOT NULL,
                name_key TEXT NOT NULL,
                variables_json TEXT NOT NULL,
                expression TEXT NOT NULL,
                display_expression TEXT NOT NULL,
                unit TEXT,
                is_active INTEGER NOT NULL DEFAULT 1,
                created_by INTEGER NOT NULL,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                FOREIGN KEY(training_id) REFERENCES training_rules(id) ON DELETE CASCADE,
                FOREIGN KEY(created_by) REFERENCES users(id)
            );
            CREATE TABLE IF NOT EXISTS knowledge_revision (
                singleton INTEGER PRIMARY KEY CHECK(singleton=1),
                revision INTEGER NOT NULL DEFAULT 1,
                updated_at TEXT NOT NULL
            );
            INSERT OR IGNORE INTO knowledge_revision(singleton,revision,updated_at)
            VALUES(1,1,CURRENT_TIMESTAMP);
            CREATE TRIGGER IF NOT EXISTS trg_documents_knowledge_insert AFTER INSERT ON documents BEGIN
                UPDATE knowledge_revision SET revision=revision+1,updated_at=CURRENT_TIMESTAMP WHERE singleton=1;
            END;
            CREATE TRIGGER IF NOT EXISTS trg_documents_knowledge_update AFTER UPDATE ON documents BEGIN
                UPDATE knowledge_revision SET revision=revision+1,updated_at=CURRENT_TIMESTAMP WHERE singleton=1;
            END;
            CREATE TRIGGER IF NOT EXISTS trg_documents_knowledge_delete AFTER DELETE ON documents BEGIN
                UPDATE knowledge_revision SET revision=revision+1,updated_at=CURRENT_TIMESTAMP WHERE singleton=1;
            END;
            CREATE TRIGGER IF NOT EXISTS trg_chunks_knowledge_insert AFTER INSERT ON chunks BEGIN
                UPDATE knowledge_revision SET revision=revision+1,updated_at=CURRENT_TIMESTAMP WHERE singleton=1;
            END;
            CREATE TRIGGER IF NOT EXISTS trg_chunks_knowledge_update AFTER UPDATE ON chunks BEGIN
                UPDATE knowledge_revision SET revision=revision+1,updated_at=CURRENT_TIMESTAMP WHERE singleton=1;
            END;
            CREATE TRIGGER IF NOT EXISTS trg_chunks_knowledge_delete AFTER DELETE ON chunks BEGIN
                UPDATE knowledge_revision SET revision=revision+1,updated_at=CURRENT_TIMESTAMP WHERE singleton=1;
            END;
            CREATE TRIGGER IF NOT EXISTS trg_training_knowledge_insert AFTER INSERT ON training_rules BEGIN
                UPDATE knowledge_revision SET revision=revision+1,updated_at=CURRENT_TIMESTAMP WHERE singleton=1;
            END;
            CREATE TRIGGER IF NOT EXISTS trg_training_knowledge_update AFTER UPDATE ON training_rules BEGIN
                UPDATE knowledge_revision SET revision=revision+1,updated_at=CURRENT_TIMESTAMP WHERE singleton=1;
            END;
            CREATE TRIGGER IF NOT EXISTS trg_training_knowledge_delete AFTER DELETE ON training_rules BEGIN
                UPDATE knowledge_revision SET revision=revision+1,updated_at=CURRENT_TIMESTAMP WHERE singleton=1;
            END;
            CREATE TRIGGER IF NOT EXISTS trg_faq_knowledge_insert AFTER INSERT ON faqs BEGIN
                UPDATE knowledge_revision SET revision=revision+1,updated_at=CURRENT_TIMESTAMP WHERE singleton=1;
            END;
            CREATE TRIGGER IF NOT EXISTS trg_faq_knowledge_update AFTER UPDATE ON faqs BEGIN
                UPDATE knowledge_revision SET revision=revision+1,updated_at=CURRENT_TIMESTAMP WHERE singleton=1;
            END;
            CREATE TRIGGER IF NOT EXISTS trg_faq_knowledge_delete AFTER DELETE ON faqs BEGIN
                UPDATE knowledge_revision SET revision=revision+1,updated_at=CURRENT_TIMESTAMP WHERE singleton=1;
            END;
            CREATE TABLE IF NOT EXISTS system_settings (
                key TEXT PRIMARY KEY,value TEXT NOT NULL,updated_by INTEGER,updated_at TEXT NOT NULL,
                FOREIGN KEY(updated_by) REFERENCES users(id)
            );
            CREATE TABLE IF NOT EXISTS admin_notifications (
                id INTEGER PRIMARY KEY AUTOINCREMENT,kind TEXT NOT NULL,title TEXT NOT NULL,
                details TEXT NOT NULL DEFAULT '{}',severity TEXT NOT NULL DEFAULT 'info',
                is_read INTEGER NOT NULL DEFAULT 0,created_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS admin_notification_reads (
                notification_id INTEGER NOT NULL,user_id INTEGER NOT NULL,read_at TEXT NOT NULL,
                PRIMARY KEY(notification_id,user_id),
                FOREIGN KEY(notification_id) REFERENCES admin_notifications(id) ON DELETE CASCADE,
                FOREIGN KEY(user_id) REFERENCES users(id) ON DELETE CASCADE
            );
            CREATE TABLE IF NOT EXISTS ai_api_slot_state (
                slot INTEGER PRIMARY KEY,
                blocked_until TEXT,
                last_status TEXT,
                last_error TEXT,
                success_count INTEGER NOT NULL DEFAULT 0,
                failure_count INTEGER NOT NULL DEFAULT 0,
                updated_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS request_counters (
                identity_key TEXT NOT NULL, window_type TEXT NOT NULL, window_key TEXT NOT NULL,
                count INTEGER NOT NULL DEFAULT 0, updated_at TEXT NOT NULL,
                PRIMARY KEY(identity_key,window_type,window_key)
            );
            CREATE TABLE IF NOT EXISTS chunk_semantic (
                document_id TEXT NOT NULL, chunk_index INTEGER NOT NULL, terms_json TEXT NOT NULL,
                ngrams_json TEXT NOT NULL, updated_at TEXT NOT NULL,
                PRIMARY KEY(document_id,chunk_index),
                FOREIGN KEY(document_id) REFERENCES documents(id) ON DELETE CASCADE
            );
            CREATE TABLE IF NOT EXISTS chunk_semantic_buckets (
                bucket TEXT NOT NULL, document_id TEXT NOT NULL, chunk_index INTEGER NOT NULL,
                PRIMARY KEY(bucket,document_id,chunk_index),
                FOREIGN KEY(document_id) REFERENCES documents(id) ON DELETE CASCADE
            );
            CREATE TABLE IF NOT EXISTS answer_feedback (
                message_id TEXT NOT NULL, user_id INTEGER, rating TEXT NOT NULL
                    CHECK(rating IN ('correct','incomplete','wrong','wrong_source','more_detail')),
                note TEXT, created_at TEXT NOT NULL, updated_at TEXT NOT NULL,
                PRIMARY KEY(message_id,user_id),
                FOREIGN KEY(message_id) REFERENCES messages(id) ON DELETE CASCADE,
                FOREIGN KEY(user_id) REFERENCES users(id) ON DELETE CASCADE
            );
            CREATE TABLE IF NOT EXISTS health_checks (
                id INTEGER PRIMARY KEY AUTOINCREMENT, component TEXT NOT NULL, status TEXT NOT NULL,
                details TEXT NOT NULL DEFAULT '{}', checked_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS backup_history (
                id TEXT PRIMARY KEY, action TEXT NOT NULL, filename TEXT, size_bytes INTEGER NOT NULL DEFAULT 0,
                actor_id INTEGER, status TEXT NOT NULL, details TEXT NOT NULL DEFAULT '{}', created_at TEXT NOT NULL,
                FOREIGN KEY(actor_id) REFERENCES users(id)
            );
            CREATE TABLE IF NOT EXISTS api_call_events (
                id INTEGER PRIMARY KEY AUTOINCREMENT, slot INTEGER, provider_label TEXT, model TEXT,
                model_route TEXT, status TEXT NOT NULL, http_status INTEGER, error_class TEXT,
                error_detail TEXT, response_ms INTEGER NOT NULL DEFAULT 0, attempt_index INTEGER NOT NULL DEFAULT 1,
                was_failover INTEGER NOT NULL DEFAULT 0, created_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS document_jobs (
                id TEXT PRIMARY KEY, document_id TEXT NOT NULL, status TEXT NOT NULL,
                progress INTEGER NOT NULL DEFAULT 0, phase TEXT, error TEXT,
                created_by INTEGER, created_at TEXT NOT NULL, updated_at TEXT NOT NULL,
                FOREIGN KEY(document_id) REFERENCES documents(id) ON DELETE CASCADE,
                FOREIGN KEY(created_by) REFERENCES users(id)
            );
            CREATE INDEX IF NOT EXISTS idx_document_jobs_updated ON document_jobs(updated_at DESC);
            CREATE INDEX IF NOT EXISTS idx_api_call_events_date ON api_call_events(created_at DESC);
            CREATE INDEX IF NOT EXISTS idx_api_call_events_slot ON api_call_events(slot,created_at DESC);
            CREATE TABLE IF NOT EXISTS login_attempts (
                identifier TEXT NOT NULL,ip_address TEXT NOT NULL,failed_count INTEGER NOT NULL DEFAULT 0,
                first_failed_at TEXT,last_failed_at TEXT,locked_until TEXT,
                PRIMARY KEY(identifier,ip_address)
            );
            CREATE INDEX IF NOT EXISTS idx_usage_user_date ON usage_events(user_id,created_at);
            CREATE INDEX IF NOT EXISTS idx_usage_external_date ON usage_events(external_user_id,created_at);
            CREATE INDEX IF NOT EXISTS idx_training_status_effective ON training_rules(status,effective_from,priority DESC);
            CREATE INDEX IF NOT EXISTS idx_gaps_status_count ON knowledge_gaps(status,occurrence_count DESC);
            CREATE INDEX IF NOT EXISTS idx_answer_cache_lookup ON answer_cache(access_scope,detail_mode,knowledge_signature,last_used_at DESC);
            CREATE INDEX IF NOT EXISTS idx_answer_cache_normalized ON answer_cache(normalized_question);
            CREATE INDEX IF NOT EXISTS idx_location_cache_expiry ON location_cache(expires_at,last_used_at);
            CREATE INDEX IF NOT EXISTS idx_math_templates_active ON math_templates(is_active,name_key,updated_at DESC);
            CREATE INDEX IF NOT EXISTS idx_faq_active_priority ON faqs(is_active,priority DESC,updated_at DESC);
            CREATE INDEX IF NOT EXISTS idx_faq_normalized ON faqs(normalized_question);
            CREATE INDEX IF NOT EXISTS idx_notification_reads_user ON admin_notification_reads(user_id,read_at DESC);
            CREATE INDEX IF NOT EXISTS idx_request_counters_updated ON request_counters(updated_at);
            CREATE INDEX IF NOT EXISTS idx_semantic_bucket_lookup ON chunk_semantic_buckets(bucket);
            CREATE INDEX IF NOT EXISTS idx_health_checks_date ON health_checks(checked_at DESC);
            CREATE INDEX IF NOT EXISTS idx_feedback_rating ON answer_feedback(rating,updated_at DESC);
            """
        )
        _add_column_if_missing(db,'training_rules','canonical_key','TEXT')
        _add_column_if_missing(db,'training_rules','supersedes_id','TEXT')
        _add_column_if_missing(db,'training_rules','visibility',"TEXT NOT NULL DEFAULT 'public'")
        _add_column_if_missing(db,'training_rules','allowed_roles_json',"TEXT NOT NULL DEFAULT '[]'")
        _add_column_if_missing(db,'training_rules','allowed_user_ids_json',"TEXT NOT NULL DEFAULT '[]'")
        _add_column_if_missing(db,'training_rules','department','TEXT')
        _add_column_if_missing(db,'faqs','visibility',"TEXT NOT NULL DEFAULT 'public'")
        _add_column_if_missing(db,'faqs','allowed_roles_json',"TEXT NOT NULL DEFAULT '[]'")
        _add_column_if_missing(db,'faqs','allowed_user_ids_json',"TEXT NOT NULL DEFAULT '[]'")
        _add_column_if_missing(db,'faqs','department','TEXT')
        _add_column_if_missing(db,'answer_cache','cache_tier',"TEXT NOT NULL DEFAULT 'approved'")
        _add_column_if_missing(db,'answer_cache','expires_at','TEXT')
        _add_column_if_missing(db,'answer_cache','approved_by','INTEGER')
        _add_column_if_missing(db,'usage_events','api_slot','INTEGER')
        _add_column_if_missing(db,'usage_events','provider_label','TEXT')
        _add_column_if_missing(db,'usage_events','model_route','TEXT')
        _add_column_if_missing(db,'usage_events','estimated_cost','REAL NOT NULL DEFAULT 0')
        _deduplicate_usernames(db)
        # Normalize ownership to exactly the configured master account when it exists.
        master = db.execute(
            "SELECT id FROM users WHERE lower(username)=lower(?) OR lower(email)=lower(?) ORDER BY CASE WHEN lower(email)=lower(?) THEN 0 ELSE 1 END,id LIMIT 1",
            (MASTER_ADMIN_USERNAME,MASTER_ADMIN_EMAIL,MASTER_ADMIN_EMAIL),
        ).fetchone()
        if master:
            db.execute("UPDATE users SET is_owner=0 WHERE id != ?", (master['id'],))
            db.execute("UPDATE users SET is_owner=1,role='admin',is_active=1 WHERE id=?", (master['id'],))
        db.execute("DROP INDEX IF EXISTS uq_single_owner")
        db.execute("CREATE UNIQUE INDEX uq_single_owner ON users(is_owner) WHERE is_owner=1")
        defaults={
            'chat_enabled':'true',
            'maintenance_message':'سرویس پاسخ‌گویی موقتاً توسط ادمین اصلی متوقف شده است.',
            'active_api_slot':'1',
            'health_last_state':'unknown',
        }
        for key,value in defaults.items():
            db.execute("INSERT OR IGNORE INTO system_settings(key,value,updated_at) VALUES (?,?,?)",(key,value,now_iso()))
        rows=db.execute("SELECT id,topic,instruction,canonical_key FROM training_rules").fetchall()
        for row in rows:
            key=row['canonical_key'] or canonical_training_key(row['topic'],row['instruction'])
            db.execute("UPDATE training_rules SET canonical_key=? WHERE id=?",(key,row['id']))
        # R22: all FAQ and active training entries have equal importance and no expiry.
        db.execute("UPDATE faqs SET priority=100, visibility='public', allowed_roles_json='[]', allowed_user_ids_json='[]', department=NULL")
        db.execute("UPDATE training_rules SET priority=100, expires_at=NULL, visibility='public', allowed_roles_json='[]', allowed_user_ids_json='[]', department=NULL WHERE status IN ('active','pending')")
        db.execute("UPDATE training_rules SET status='active', approved_by=COALESCE(approved_by,created_by), effective_from=COALESCE(created_at,?) WHERE status='pending'",(now_iso(),))
        rebuild_training_fts(db)
        rebuild_faq_fts(db)
        backfill_semantic_index(db)
        # Reset daily/monthly counters when the deployment starts in a new period.
        _refresh_all_quota_periods(db)


def system_setting(key: str, default: str = "") -> str:
    with get_db() as db:
        row = db.execute("SELECT value FROM system_settings WHERE key = ?", (key,)).fetchone()
    return row["value"] if row else default


def system_setting_bool(key: str, default: bool = False) -> bool:
    return system_setting(key, "true" if default else "false").lower() in {
        "1", "true", "yes", "on"
    }


def update_system_setting(key: str, value: str, admin_id: int) -> None:
    with get_db() as db:
        db.execute(
            """
            INSERT INTO system_settings(key, value, updated_by, updated_at)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(key) DO UPDATE SET
                value = excluded.value,
                updated_by = excluded.updated_by,
                updated_at = excluded.updated_at
            """,
            (key, value, admin_id, now_iso()),
        )


class ApiSlotLimitError(Exception):
    def __init__(self, status_code: int, detail: str, retry_after_seconds: int | None = None):
        super().__init__(detail)
        self.status_code = status_code
        self.detail = detail
        self.retry_after_seconds = retry_after_seconds


def _parse_utc(value: str | None) -> datetime | None:
    if not value:
        return None
    try:
        parsed = datetime.fromisoformat(value)
        return parsed if parsed.tzinfo else parsed.replace(tzinfo=timezone.utc)
    except ValueError:
        return None


def _active_api_slot_number() -> int:
    try:
        value = int(system_setting('active_api_slot', '1'))
    except (TypeError, ValueError):
        value = 1
    return max(1, min(4, value))


def ordered_available_ai_slots() -> list[dict[str, Any]]:
    slots = configured_ai_slots()
    if not slots:
        return []
    active = _active_api_slot_number()
    slots.sort(key=lambda item: ((int(item['slot'])-active) % 4, int(item['slot'])))
    now = datetime.now(timezone.utc)
    with get_db() as db:
        rows = {int(row['slot']): dict(row) for row in db.execute("SELECT * FROM ai_api_slot_state").fetchall()}
    available = []
    for slot in slots:
        state = rows.get(int(slot['slot']))
        blocked_until = _parse_utc(state.get('blocked_until') if state else None)
        if blocked_until and blocked_until > now:
            continue
        available.append(slot)
    return available


def mark_api_slot_success(slot: int) -> None:
    ts = now_iso()
    with get_db() as db:
        db.execute(
            """INSERT INTO ai_api_slot_state(slot,blocked_until,last_status,last_error,success_count,failure_count,updated_at)
            VALUES (?,NULL,'active',NULL,1,0,?)
            ON CONFLICT(slot) DO UPDATE SET blocked_until=NULL,last_status='active',last_error=NULL,
                success_count=ai_api_slot_state.success_count+1,updated_at=excluded.updated_at""",
            (slot,ts),
        )
        db.execute(
            """INSERT INTO system_settings(key,value,updated_at) VALUES('active_api_slot',?,?)
            ON CONFLICT(key) DO UPDATE SET value=excluded.value,updated_at=excluded.updated_at""",
            (str(slot),ts),
        )


def mark_api_slot_blocked(slot: int, reason: str, seconds: int, status: str='limited') -> None:
    until = (datetime.now(timezone.utc)+timedelta(seconds=max(15,seconds))).isoformat()
    with get_db() as db:
        db.execute(
            """INSERT INTO ai_api_slot_state(slot,blocked_until,last_status,last_error,success_count,failure_count,updated_at)
            VALUES (?,?,?,?,0,1,?)
            ON CONFLICT(slot) DO UPDATE SET blocked_until=excluded.blocked_until,last_status=excluded.last_status,
                last_error=excluded.last_error,failure_count=ai_api_slot_state.failure_count+1,updated_at=excluded.updated_at""",
            (slot,until,status,sanitize_answer_text(reason)[:500],now_iso()),
        )


def record_api_call_event(
    *,
    slot: int | None,
    provider_label: str,
    model: str | None,
    model_route: str,
    status: str,
    response_ms: int,
    attempt_index: int = 1,
    was_failover: bool = False,
    http_status: int | None = None,
    error_class: str | None = None,
    error_detail: str | None = None,
) -> None:
    """Record each provider attempt without storing API keys or request content."""
    with get_db() as db:
        db.execute(
            """INSERT INTO api_call_events(
                slot,provider_label,model,model_route,status,http_status,error_class,error_detail,
                response_ms,attempt_index,was_failover,created_at
            ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)""",
            (
                slot, provider_label[:120], (model or '')[:200], model_route[:40], status[:40],
                http_status, (error_class or '')[:80] or None, sanitize_answer_text(error_detail or '')[:500] or None,
                max(0,int(response_ms)), max(1,int(attempt_index)), int(bool(was_failover)), now_iso(),
            ),
        )


def api_call_health_stats(hours: int = 1) -> dict[str, Any]:
    hours=max(1,min(int(hours),168));cutoff=(datetime.now(timezone.utc)-timedelta(hours=hours)).isoformat()
    with get_db() as db:
        row=db.execute(
            """SELECT COUNT(*) attempts,
                      SUM(CASE WHEN status='success' THEN 1 ELSE 0 END) successes,
                      SUM(CASE WHEN status!='success' THEN 1 ELSE 0 END) failures,
                      SUM(CASE WHEN was_failover=1 AND status='success' THEN 1 ELSE 0 END) failover_successes,
                      CAST(COALESCE(AVG(CASE WHEN status='success' THEN response_ms END),0) AS INTEGER) avg_success_ms
               FROM api_call_events WHERE created_at>=?""",
            (cutoff,),
        ).fetchone()
        by_slot=[dict(x) for x in db.execute(
            """SELECT COALESCE(slot,0) slot,provider_label,COUNT(*) attempts,
                      SUM(CASE WHEN status='success' THEN 1 ELSE 0 END) successes,
                      SUM(CASE WHEN status!='success' THEN 1 ELSE 0 END) failures
               FROM api_call_events WHERE created_at>=? GROUP BY COALESCE(slot,0),provider_label ORDER BY slot""",
            (cutoff,),
        ).fetchall()]
    attempts=int(row['attempts'] or 0);failures=int(row['failures'] or 0)
    return {
        'hours':hours,'attempts':attempts,'successes':int(row['successes'] or 0),'failures':failures,
        'failure_rate_percent':round(failures/attempts*100,1) if attempts else 0.0,
        'failover_successes':int(row['failover_successes'] or 0),'avg_success_ms':int(row['avg_success_ms'] or 0),
        'by_slot':by_slot,
    }


def api_pool_public_status() -> dict[str, Any]:
    configured = {int(item['slot']): item for item in configured_ai_slots()}
    active = _active_api_slot_number()
    with get_db() as db:
        states = {int(row['slot']): dict(row) for row in db.execute("SELECT * FROM ai_api_slot_state").fetchall()}
    items=[]
    now=datetime.now(timezone.utc)
    for slot in range(1,5):
        config=configured.get(slot);state=states.get(slot,{})
        blocked=_parse_utc(state.get('blocked_until'))
        items.append({
            'slot':slot,'configured':bool(config),'active':bool(config and slot==active),
            'provider':config.get('label') if config else None,'model':config.get('model') if config else None,
            'base_url':config.get('base_url') if config else None,
            'status':'blocked' if blocked and blocked>now else ('active' if config and slot==active else 'ready' if config else 'empty'),
            'blocked_until':state.get('blocked_until'),'last_status':state.get('last_status'),
            'last_error':state.get('last_error'),'success_count':int(state.get('success_count') or 0),
            'failure_count':int(state.get('failure_count') or 0),
        })
    return {'active_slot':active,'slots':items}


def notify_admin(kind: str, title: str, details: dict[str, Any] | None = None, severity: str = "info") -> None:
    with get_db() as db:
        db.execute(
            "INSERT INTO admin_notifications(kind, title, details, severity, created_at) VALUES (?, ?, ?, ?, ?)",
            (kind, title, json.dumps(details or {}, ensure_ascii=False), severity, now_iso()),
        )


def notify_admin_once(kind: str, title: str, details: dict[str, Any] | None = None, severity: str = 'info', dedupe_hours: int = 24) -> bool:
    cutoff=(datetime.now(timezone.utc)-timedelta(hours=max(1,dedupe_hours))).isoformat()
    signature=hashlib.sha256(json.dumps(details or {},ensure_ascii=False,sort_keys=True).encode('utf-8')).hexdigest()[:16]
    dedupe_title=f"{title} [{signature}]"
    with get_db() as db:
        exists=db.execute("SELECT 1 FROM admin_notifications WHERE kind=? AND title=? AND created_at>=? LIMIT 1",(kind,dedupe_title,cutoff)).fetchone()
        if exists:
            return False
        db.execute("INSERT INTO admin_notifications(kind,title,details,severity,created_at) VALUES(?,?,?,?,?)",(kind,dedupe_title,json.dumps(details or {},ensure_ascii=False),severity,now_iso()))
    return True


def _backup_health_state() -> dict[str, Any]:
    with get_db() as db:
        row=db.execute("SELECT created_at,filename,details FROM backup_history WHERE action IN ('backup','auto_backup') AND status='success' ORDER BY created_at DESC LIMIT 1").fetchone()
    last_at=row['created_at'] if row else None
    age_hours=None
    if last_at:
        parsed=_parse_utc(last_at)
        if parsed:
            age_hours=round((datetime.now(timezone.utc)-parsed).total_seconds()/3600,1)
    overdue=bool(AUTO_BACKUP_ENABLED and (age_hours is None or age_hours>BACKUP_OVERDUE_WARNING_HOURS))
    return {'enabled':AUTO_BACKUP_ENABLED,'last_success_at':last_at,'last_filename':row['filename'] if row else None,'age_hours':age_hours,'overdue':overdue}


def _health_snapshot() -> dict[str, Any]:
    checked=now_iso();db_ok=False;storage_ok=False;integrity='unknown';error=None
    try:
        with get_db() as db:
            db.execute('SELECT 1').fetchone()
            integrity=str(db.execute('PRAGMA quick_check').fetchone()[0])
        db_ok=integrity.lower()=='ok'
        probe=UPLOAD_DIR/'.health-probe'
        probe.write_text('ok',encoding='utf-8');probe.unlink(missing_ok=True)
        backup_probe=BACKUP_DIR/'.health-probe'
        backup_probe.write_text('ok',encoding='utf-8');backup_probe.unlink(missing_ok=True)
        storage_ok=True
    except Exception as exc:
        error=sanitize_answer_text(str(exc))[:500]
    usage=shutil.disk_usage(DB_PATH.parent)
    disk_percent=round((usage.used/usage.total*100) if usage.total else 0.0,1)
    pool=api_pool_public_status()
    configured=[item for item in pool['slots'] if item['configured']]
    available=[item for item in configured if item['status']!='blocked']
    cutoff=(datetime.now(timezone.utc)-timedelta(hours=1)).isoformat()
    with get_db() as db:
        recent=db.execute("SELECT COUNT(*) total,SUM(CASE WHEN event_type IN ('self_analysis','answered','training_answer') THEN 1 ELSE 0 END) ai_count FROM usage_events WHERE created_at>=?",(cutoff,)).fetchone()
        document_failures=int(db.execute("SELECT COUNT(*) FROM document_jobs WHERE status='failed' AND updated_at>=?",(cutoff,)).fetchone()[0])
    api_stats=api_call_health_stats(1)
    backup_state=_backup_health_state()
    status='healthy';reasons=[]
    if not db_ok or not storage_ok:
        status='critical';reasons.append('database_or_storage')
    if configured and not available:
        status='critical';reasons.append('all_api_slots_blocked')
    if api_stats['attempts']>=4 and api_stats['failure_rate_percent']>=HEALTH_ERROR_RATE_WARNING_PERCENT:
        status='warning' if status=='healthy' else status;reasons.append('api_error_rate_high')
    if document_failures>0:
        status='warning' if status=='healthy' else status;reasons.append('document_processing_failed')
    if disk_percent>=HEALTH_DISK_WARNING_PERCENT:
        status='warning' if status=='healthy' else status;reasons.append('disk_usage_high')
    if backup_state['overdue']:
        status='warning' if status=='healthy' else status;reasons.append('backup_overdue')
    replica_hint=os.getenv('RAILWAY_REPLICA_ID') or os.getenv('RAILWAY_REPLICA_INDEX')
    return {
        'status':status,'checked_at':checked,'database':db_ok,'database_integrity':integrity,
        'storage':storage_ok,'disk_used_percent':disk_percent,'disk_free_bytes':usage.free,
        'api_configured':len(configured),'api_available':len(available),'api_pool':pool,
        'api_last_hour':api_stats,'recent_requests':int(recent['total'] or 0),
        'document_failures_last_hour':document_failures,'backup':backup_state,
        'sqlite_single_replica_mode':SQLITE_SINGLE_REPLICA_MODE,'replica_hint':replica_hint,
        'reasons':reasons,'error':error,
    }


def run_health_check(*, notify: bool=True) -> dict[str, Any]:
    snapshot=_health_snapshot()
    with get_db() as db:
        db.execute("INSERT INTO health_checks(component,status,details,checked_at) VALUES('system',?,?,?)",(snapshot['status'],json.dumps(snapshot,ensure_ascii=False),snapshot['checked_at']))
        cutoff=(datetime.now(timezone.utc)-timedelta(days=14)).isoformat()
        db.execute('DELETE FROM health_checks WHERE checked_at<?',(cutoff,))
        old=db.execute("SELECT value FROM system_settings WHERE key='health_last_state'").fetchone()
        old_state=old['value'] if old else 'unknown'
        db.execute("""INSERT INTO system_settings(key,value,updated_at) VALUES('health_last_state',?,?)
          ON CONFLICT(key) DO UPDATE SET value=excluded.value,updated_at=excluded.updated_at""",(snapshot['status'],snapshot['checked_at']))
    if notify and snapshot['status']!=old_state:
        severity='danger' if snapshot['status']=='critical' else 'warning' if snapshot['status']=='warning' else 'success'
        notify_admin('health_state',f"وضعیت سلامت سیستم: {snapshot['status']}",{'previous':old_state,'reasons':snapshot['reasons'],'disk_used_percent':snapshot['disk_used_percent'],'api_available':snapshot['api_available'],'api_failure_rate_percent':snapshot.get('api_last_hour',{}).get('failure_rate_percent'),'backup_overdue':snapshot.get('backup',{}).get('overdue')},severity)
    return snapshot


async def _health_monitor_loop() -> None:
    while True:
        try:
            await asyncio.to_thread(maybe_create_automatic_backup)
        except asyncio.CancelledError:
            raise
        except Exception as exc:
            try:
                notify_admin_once('auto_backup_failed','پشتیبان‌گیری خودکار ناموفق بود',{'error':sanitize_answer_text(str(exc))[:300]},'danger',6)
            except Exception:
                pass
        try:
            await asyncio.to_thread(run_health_check,notify=True)
        except asyncio.CancelledError:
            raise
        except Exception as exc:
            try:
                notify_admin_once('health_monitor_error','خطا در اجرای پایش سلامت',{'error':sanitize_answer_text(str(exc))[:300]},'danger',6)
            except Exception:
                pass
        await asyncio.sleep(HEALTH_MONITOR_INTERVAL_SECONDS)


def _safe_zip_member(name: str) -> bool:
    path=Path(name)
    return bool(name) and not path.is_absolute() and '..' not in path.parts and not name.startswith(('/', '\\'))


def _create_backup_bytes_unlocked(
    actor_id: int | None = None,
    *,
    action: str = 'backup',
    persist_to_disk: bool = False,
) -> tuple[bytes,str,str]:
    if action not in {'backup','auto_backup'}:
        raise ValueError('invalid backup action')
    backup_id=str(uuid.uuid4());stamp=datetime.now(timezone.utc).strftime('%Y%m%d_%H%M%S')
    filename=f'barsan_backup_{stamp}.zip'
    temp_root=Path(tempfile.gettempdir())/f'barsan-backup-{backup_id}';temp_root.mkdir(parents=True,exist_ok=True)
    temp_db=temp_root/'barsan.db'
    stored_path: Path | None=None
    try:
        with get_db() as source, sqlite3.connect(temp_db) as dest:
            source.backup(dest)
        manifest={
            'format':'barsan-backup-v1','release':'R24_RESUMABLE_UPLOAD_GOOGLE_DOCS_FAST_VOICE','created_at':now_iso(),
            'database':'barsan.db','uploads_prefix':'uploads/','includes_secrets':False,
        }
        buffer=io.BytesIO()
        with zipfile.ZipFile(buffer,'w',compression=zipfile.ZIP_DEFLATED,compresslevel=6) as archive:
            archive.write(temp_db,'barsan.db')
            archive.writestr('backup_manifest.json',json.dumps(manifest,ensure_ascii=False,indent=2))
            for path in sorted(UPLOAD_DIR.glob('*')):
                if path.is_file():
                    archive.write(path,f'uploads/{path.name}')
        payload=buffer.getvalue()
        if len(payload)>BACKUP_MAX_MB*1024*1024:
            raise HTTPException(status_code=413,detail=f'حجم فایل پشتیبان از سقف {BACKUP_MAX_MB} مگابایت بیشتر شد.')
        details={'release':'R24_RESUMABLE_UPLOAD_GOOGLE_DOCS_FAST_VOICE','automatic':action=='auto_backup'}
        if persist_to_disk:
            BACKUP_DIR.mkdir(parents=True,exist_ok=True)
            stored_path=BACKUP_DIR/filename
            temp_path=stored_path.with_suffix('.zip.tmp')
            temp_path.write_bytes(payload);temp_path.replace(stored_path)
            details['stored_path']=str(stored_path)
        with get_db() as db:
            db.execute("INSERT INTO backup_history(id,action,filename,size_bytes,actor_id,status,details,created_at) VALUES(?,?,?,?,?,'success',?,?)",
                (backup_id,action,filename,len(payload),actor_id,json.dumps(details,ensure_ascii=False),now_iso()))
        return payload,filename,backup_id
    except Exception as exc:
        if stored_path:
            stored_path.unlink(missing_ok=True)
        try:
            with get_db() as db:
                db.execute("INSERT OR REPLACE INTO backup_history(id,action,filename,size_bytes,actor_id,status,details,created_at) VALUES(?,?,?,?,?,'failed',?,?)",
                    (backup_id,action,filename,0,actor_id,json.dumps({'error':sanitize_answer_text(str(exc))[:500]},ensure_ascii=False),now_iso()))
        except Exception:
            pass
        raise
    finally:
        shutil.rmtree(temp_root,ignore_errors=True)


def create_backup_bytes(
    actor_id: int | None = None,
    *,
    action: str = 'backup',
    persist_to_disk: bool = False,
) -> tuple[bytes,str,str]:
    with _BACKUP_LOCK:
        return _create_backup_bytes_unlocked(actor_id, action=action, persist_to_disk=persist_to_disk)


def _prune_automatic_backups() -> None:
    with get_db() as db:
        rows=db.execute("SELECT id,details FROM backup_history WHERE action='auto_backup' AND status='success' ORDER BY created_at DESC").fetchall()
        for row in rows[AUTO_BACKUP_RETENTION:]:
            try:
                details=json.loads(row['details'] or '{}')
            except json.JSONDecodeError:
                details={}
            path=Path(details.get('stored_path') or '')
            if path and path.parent==BACKUP_DIR:
                path.unlink(missing_ok=True)
            db.execute("DELETE FROM backup_history WHERE id=?",(row['id'],))


def maybe_create_automatic_backup() -> dict[str, Any] | None:
    if not AUTO_BACKUP_ENABLED:
        return None
    state=_backup_health_state()
    if state['age_hours'] is not None and state['age_hours']<AUTO_BACKUP_INTERVAL_HOURS:
        return None
    payload,filename,backup_id=create_backup_bytes(None,action='auto_backup',persist_to_disk=True)
    _prune_automatic_backups()
    notify_admin('auto_backup','پشتیبان خودکار با موفقیت ایجاد شد',{'backup_id':backup_id,'filename':filename,'size_bytes':len(payload)},'success')
    return {'backup_id':backup_id,'filename':filename,'size_bytes':len(payload)}


def _restore_backup_bytes_unlocked(payload: bytes, actor_id: int) -> dict[str,Any]:
    restore_id=str(uuid.uuid4())
    if len(payload)>BACKUP_MAX_MB*1024*1024:
        raise HTTPException(status_code=413,detail=f'حجم فایل بازیابی از سقف {BACKUP_MAX_MB} مگابایت بیشتر است.')
    temp_root=Path(tempfile.gettempdir())/f'barsan-restore-{restore_id}';temp_root.mkdir(parents=True,exist_ok=True)
    try:
        try:
            archive=zipfile.ZipFile(io.BytesIO(payload))
        except zipfile.BadZipFile as exc:
            raise HTTPException(status_code=400,detail='فایل ZIP پشتیبان معتبر نیست.') from exc
        infos=archive.infolist()
        if not infos or any(not _safe_zip_member(info.filename) for info in infos):
            raise HTTPException(status_code=400,detail='مسیر غیرمجاز داخل فایل پشتیبان شناسایی شد.')
        expanded=sum(max(0,info.file_size) for info in infos)
        if expanded>BACKUP_MAX_MB*1024*1024:
            raise HTTPException(status_code=413,detail='حجم بازشده فایل پشتیبان بیش از حد مجاز است.')
        names={info.filename for info in infos}
        if 'barsan.db' not in names or 'backup_manifest.json' not in names:
            raise HTTPException(status_code=400,detail='این فایل، پشتیبان معتبر بارسان نیست.')
        try:
            manifest=json.loads(archive.read('backup_manifest.json'))
        except Exception as exc:
            raise HTTPException(status_code=400,detail='Manifest فایل پشتیبان معتبر نیست.') from exc
        if manifest.get('format')!='barsan-backup-v1':
            raise HTTPException(status_code=400,detail='نسخه ساختار فایل پشتیبان پشتیبانی نمی‌شود.')
        candidate=temp_root/'candidate.db';candidate.write_bytes(archive.read('barsan.db'))
        try:
            with sqlite3.connect(candidate) as check:
                integrity=str(check.execute('PRAGMA integrity_check').fetchone()[0])
                tables={row[0] for row in check.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
        except sqlite3.DatabaseError as exc:
            raise HTTPException(status_code=400,detail='دیتابیس داخل پشتیبان خراب یا نامعتبر است.') from exc
        if integrity.lower()!='ok' or not {'users','documents','messages'}.issubset(tables):
            raise HTTPException(status_code=400,detail='اعتبارسنجی دیتابیس پشتیبان ناموفق بود.')
        restored_uploads=temp_root/'uploads';restored_uploads.mkdir()
        for info in infos:
            if info.filename.startswith('uploads/') and not info.is_dir():
                name=Path(info.filename).name
                if name:
                    (restored_uploads/name).write_bytes(archive.read(info.filename))
        # SQLite backup API replaces the live database atomically at page level.
        with sqlite3.connect(candidate) as source, sqlite3.connect(DB_PATH,timeout=60) as destination:
            source.backup(destination)
        UPLOAD_DIR.mkdir(parents=True,exist_ok=True)
        for current in UPLOAD_DIR.glob('*'):
            if current.is_file(): current.unlink(missing_ok=True)
        for restored in restored_uploads.glob('*'):
            shutil.copy2(restored,UPLOAD_DIR/restored.name)
        ensure_schema();seed_admin()
        with get_db() as db:
            actor_row=db.execute("SELECT id FROM users WHERE is_owner=1 ORDER BY id LIMIT 1").fetchone()
            actor_after=int(actor_row['id']) if actor_row else None
            db.execute("INSERT INTO backup_history(id,action,filename,size_bytes,actor_id,status,details,created_at) VALUES(?,?,?,?,?,'success',?,?)",
                (restore_id,'restore','uploaded-backup.zip',len(payload),actor_after,json.dumps({'source_release':manifest.get('release'),'integrity':integrity},ensure_ascii=False),now_iso()))
        return {'ok':True,'restore_id':restore_id,'source_release':manifest.get('release'),'uploads_restored':len(list(restored_uploads.glob('*'))),'actor_id':actor_after}
    finally:
        shutil.rmtree(temp_root,ignore_errors=True)


def restore_backup_bytes(payload: bytes, actor_id: int) -> dict[str,Any]:
    with _BACKUP_LOCK:
        return _restore_backup_bytes_unlocked(payload, actor_id)


def record_usage(
    *,
    user_id: int | None,
    external_user_id: str | None,
    event_type: str,
    usage: dict[str, Any],
    model: str,
    response_ms: int,
) -> None:
    """Persist actual provider usage plus route/API metadata for cost dashboards."""
    with get_db() as db:
        db.execute(
            """
            INSERT INTO usage_events(
                user_id, external_user_id, event_type, prompt_tokens,
                output_tokens, total_tokens, model, response_ms,
                api_slot, provider_label, model_route, estimated_cost, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                user_id,
                external_user_id,
                event_type,
                int(usage.get("prompt_tokens", 0)),
                int(usage.get("output_tokens", 0)),
                int(usage.get("total_tokens", 0)),
                model,
                response_ms,
                int(usage.get("api_slot")) if usage.get("api_slot") is not None else None,
                str(usage.get("provider_label") or ""),
                str(usage.get("model_route") or "zero_token"),
                float(usage.get("estimated_cost") or 0.0),
                now_iso(),
            ),
        )


def estimate_tokens(text: str) -> int:
    return max(1, math.ceil(len(text) / 4)) if text else 0


def rebuild_training_fts(db: sqlite3.Connection) -> None:
    db.execute("DELETE FROM training_fts")
    rows = db.execute(
        "SELECT id, topic, instruction, answer FROM training_rules WHERE status IN ('active','pending')"
    ).fetchall()
    db.executemany(
        "INSERT INTO training_fts(topic, instruction, answer, training_id) VALUES (?, ?, ?, ?)",
        [(r["topic"], r["instruction"], r["answer"], r["id"]) for r in rows],
    )


def rebuild_faq_fts(db: sqlite3.Connection) -> None:
    """Rebuild the compact FAQ candidate index after a management write."""
    db.execute("DELETE FROM faq_fts")
    rows = db.execute("SELECT id,question,aliases_json FROM faqs WHERE is_active=1").fetchall()
    values=[]
    for row in rows:
        try:
            aliases=' '.join(str(value) for value in json.loads(row['aliases_json'] or '[]'))
        except (json.JSONDecodeError,TypeError):
            aliases=''
        values.append((row['question'],aliases,row['id']))
    if values:
        db.executemany("INSERT INTO faq_fts(question,aliases,faq_id) VALUES(?,?,?)",values)


_TRAINING_STOPWORDS={'است','هست','شود','می‌شود','می شود','برای','این','آن','از','به','در','با','و','یا','جدید','قبلی','مبلغ','قیمت','مقدار','اعلام','تغییر','هزینه','تومان','هزار','میلیون','جایگزین'}
_TRAINING_TOKEN_ALIASES={'لغو':'کنسلی','لغوی':'کنسلی','جریمه':'کنسلی','خوابار':'خاور'}

def _significant_tokens(*texts: str) -> set[str]:
    tokens=set()
    for text in texts:
        for token in normalize_text(text).split():
            if len(token)>=2 and token not in _TRAINING_STOPWORDS and not token.isdigit():
                tokens.add(_TRAINING_TOKEN_ALIASES.get(token,token))
    return tokens


def canonical_training_key(topic: str, instruction: str='') -> str:
    tokens=sorted(_significant_tokens(topic) or _significant_tokens(instruction))
    return '|'.join(tokens[:16]) or normalize_text(topic or instruction)[:240]


def _token_overlap_score(question: str, *texts: str) -> float:
    return _retrieval_score(question, "\n".join(texts))


def _key_similarity(a: str,b: str) -> float:
    aa={x for x in a.split('|') if x};bb={x for x in b.split('|') if x}
    if not aa or not bb:return 0.0
    return len(aa&bb)/len(aa|bb)


def retrieve_training(question: str, user: dict[str, Any] | None = None, integration: bool = False) -> list[dict[str, Any]]:
    now=now_iso();match_expr=build_fts_query(question)
    with get_db() as db:
        try:
            rows=db.execute(
                """SELECT tr.*,bm25(training_fts) AS fts_rank
                   FROM training_fts JOIN training_rules tr ON tr.id=training_fts.training_id
                   WHERE training_fts MATCH ? AND tr.status='active' AND tr.effective_from<=?
                     AND (tr.expires_at IS NULL OR tr.expires_at>?)
                   ORDER BY fts_rank ASC,tr.updated_at DESC LIMIT 160""",
                (match_expr,now,now),
            ).fetchall()
        except sqlite3.OperationalError:
            rows=[]
        if not rows:
            rows=db.execute(
                """SELECT * FROM training_rules WHERE status='active' AND effective_from<=?
                   AND (expires_at IS NULL OR expires_at>?) ORDER BY updated_at DESC LIMIT 240""",
                (now,now),
            ).fetchall()
    results=[]
    for row in rows:
        if not content_accessible(row,user,integration): continue
        combined=f"{row['topic']}\n{row['instruction']}\n{row['answer']}"
        relevance=_retrieval_score(question,combined,row['topic'])
        if relevance<TRAINING_RELEVANCE_MIN_SCORE: continue
        results.append({'source_type':'training','training_id':row['id'],'document_id':f"training:{row['id']}",
            'file_name':f"آموزش مدیریتی — {row['topic']}",'chunk_index':0,'content':row['answer'],'answer':row['answer'],
            'priority':100,'score':round(min(1.5,relevance+0.01),4),'excerpt':row['answer'][:500],'effective_from':row['effective_from']})
    if not results:
        with get_db() as db:
            fallback_rows=db.execute(
                """SELECT * FROM training_rules WHERE status='active' AND effective_from<=?
                   AND (expires_at IS NULL OR expires_at>?) ORDER BY updated_at DESC LIMIT 240""",
                (now,now),
            ).fetchall()
        for row in fallback_rows:
            if not content_accessible(row,user,integration): continue
            combined=f"{row['topic']}\n{row['instruction']}\n{row['answer']}"
            relevance=_retrieval_score(question,combined,row['topic'])
            if relevance<TRAINING_RELEVANCE_MIN_SCORE: continue
            results.append({'source_type':'training','training_id':row['id'],'document_id':f"training:{row['id']}",
                'file_name':f"آموزش مدیریتی — {row['topic']}",'chunk_index':0,'content':row['answer'],'answer':row['answer'],
                'priority':100,'score':round(min(1.5,relevance+0.01),4),'excerpt':row['answer'][:500],'effective_from':row['effective_from']})
    results.sort(key=lambda item:item['score'],reverse=True)
    return results[:min(6,RETRIEVAL_TOP_K)]


def normalize_faq_aliases(values: list[str] | str | None) -> list[str]:
    if values is None:
        return []
    raw = values if isinstance(values,list) else re.split(r'[|؛;\n]+',str(values))
    result=[];seen=set()
    for value in raw:
        clean=sanitize_answer_text(str(value)).strip()
        key=canonical_question_for_cache(clean)
        if clean and key and key not in seen:
            result.append(clean[:1000]);seen.add(key)
    return result[:50]


def _faq_match_score(question: str, candidate: str) -> float:
    q=canonical_question_for_cache(question);c=canonical_question_for_cache(candidate)
    if not q or not c:return 0.0
    if q==c:return 1.0
    qa={x for x in search_tokens(q) if x not in _PERSIAN_STOPWORDS};ca={x for x in search_tokens(c) if x not in _PERSIAN_STOPWORDS}
    jac=len(qa&ca)/len(qa|ca) if qa and ca else 0.0
    containment=len(qa&ca)/len(qa) if qa else 0.0
    seq=SequenceMatcher(None,q,c).ratio()
    score=min(1.0,0.42*jac+0.33*containment+0.25*seq)
    # A short FAQ alias fully contained in the operator's wording is a strong match.
    if len(ca)>=2 and ca.issubset(qa):score=max(score,0.93)
    if len(qa)>=2 and qa.issubset(ca):score=max(score,0.90)
    return score


def _faq_revision_signature(db: sqlite3.Connection) -> str:
    row=db.execute(
        "SELECT COUNT(*),COALESCE(MAX(updated_at),''),COALESCE(SUM(priority),0),COALESCE(SUM(is_active),0) FROM faqs"
    ).fetchone()
    return hashlib.blake2s(repr(tuple(row)).encode('utf-8'),digest_size=8).hexdigest()


def find_faq_answer(question: str, user: dict[str, Any] | None = None, integration: bool = False) -> dict[str, Any] | None:
    normalized=canonical_question_for_cache(question)
    if len(normalized)<2:return None
    scope=cache_access_scope(user,integration)
    with get_db() as db:
        revision=_faq_revision_signature(db)
        cache_key=(normalized,scope,revision)
        hot=_FAQ_RESULT_CACHE.get(cache_key)
        if hot is False:return None
        if isinstance(hot,dict):return hot
        exact=db.execute("SELECT * FROM faqs WHERE is_active=1 AND normalized_question=? ORDER BY priority DESC,updated_at DESC LIMIT 1",(normalized,)).fetchone()
        if exact and content_accessible(exact,user,integration):
            row=exact;score=1.0
        else:
            rows=[]
            fts_query=build_fts_query(question)
            if fts_query:
                try:
                    rows=db.execute(
                        """SELECT f.* FROM faq_fts x JOIN faqs f ON f.id=x.faq_id
                           WHERE faq_fts MATCH ? AND f.is_active=1
                           ORDER BY bm25(faq_fts),f.priority DESC LIMIT 160""",
                        (fts_query,),
                    ).fetchall()
                except sqlite3.OperationalError:
                    rows=[]
            if not rows:
                tokens=[x for x in search_tokens(question) if len(x)>=2 and x not in _PERSIAN_STOPWORDS][:4]
                if tokens:
                    clauses=' OR '.join('(question LIKE ? OR aliases_json LIKE ?)' for _ in tokens)
                    params=[value for token in tokens for value in (f'%{token}%',f'%{token}%')]
                    rows=db.execute(f"SELECT * FROM faqs WHERE is_active=1 AND ({clauses}) ORDER BY priority DESC,updated_at DESC LIMIT 160",params).fetchall()
            row=None;score=0.0
            for candidate in rows:
                if not content_accessible(candidate,user,integration):
                    continue
                try:aliases=json.loads(candidate['aliases_json'] or '[]')
                except json.JSONDecodeError:aliases=[]
                candidate_score=max([_faq_match_score(question,candidate['question'])]+[_faq_match_score(question,a) for a in aliases])
                candidate_score=min(1.0,candidate_score+min(0.04,int(candidate['priority'])/25000))
                if candidate_score>score:
                    row=candidate;score=candidate_score
        if row is None or score<FAQ_FUZZY_THRESHOLD:
            _FAQ_RESULT_CACHE.set(cache_key,False,ttl_seconds=120)
            return None
        result={
        'faq_id':row['id'],'question':row['question'],'answer':sanitize_answer_text(row['answer']),
        'score':round(score,4),'priority':int(row['priority']),
        'source':{'source_type':'faq','document_id':f"faq:{row['id']}",'file_name':'سؤالات متداول','chunk_index':0,'score':round(score,4),'excerpt':sanitize_answer_text(row['answer'])[:500]},
    }
    _FAQ_RESULT_CACHE.set(cache_key,result)
    return result


def _faq_row_value(row: dict[str, Any], *keys: str) -> Any:
    normalized={normalize_text(str(k)).replace(' ',''):v for k,v in row.items() if k is not None}
    for key in keys:
        token=normalize_text(key).replace(' ','')
        if token in normalized:return normalized[token]
    return None


def parse_faq_import(filename: str, data: bytes) -> list[dict[str, Any]]:
    ext=Path(filename).suffix.lower();rows=[]
    if ext=='.xlsx':
        wb=load_workbook(io.BytesIO(data),read_only=True,data_only=True);ws=wb.active
        values=list(ws.iter_rows(values_only=True))
        if not values:return []
        headers=[str(x or '').strip() for x in values[0]]
        rows=[dict(zip(headers,line)) for line in values[1:]]
    elif ext=='.csv':
        text=data.decode('utf-8-sig',errors='replace');rows=list(csv.DictReader(io.StringIO(text)))
    elif ext=='.json':
        parsed=json.loads(data.decode('utf-8-sig',errors='strict'))
        if isinstance(parsed,dict):parsed=parsed.get('faqs') or parsed.get('items') or []
        if not isinstance(parsed,list):raise HTTPException(status_code=400,detail='ساختار JSON باید آرایه‌ای از سؤال و پاسخ باشد.')
        rows=[item for item in parsed if isinstance(item,dict)]
    elif ext in {'.txt','.md'}:
        text=data.decode('utf-8-sig',errors='replace');rows=[]
        for line in text.splitlines():
            line=line.strip()
            if not line:continue
            parts=re.split(r'\t|\s*\|\s*',line,maxsplit=2)
            if len(parts)>=2:rows.append({'question':parts[0],'answer':parts[1],'aliases':parts[2] if len(parts)>2 else ''})
    else:
        raise HTTPException(status_code=400,detail='برای سؤالات متداول فقط XLSX، CSV، JSON، TXT یا MD مجاز است.')
    result=[]
    for row in rows:
        q=_faq_row_value(row,'question','سوال','سؤال','پرسش')
        a=_faq_row_value(row,'answer','جواب','پاسخ')
        if not q or not a:continue
        aliases=_faq_row_value(row,'aliases','alias','کلیدواژه','عبارت های مشابه','سوالات مشابه') or ''
        priority_raw=_faq_row_value(row,'priority','اولویت')
        active_raw=_faq_row_value(row,'active','is_active','فعال')
        try:priority=max(1,min(999,int(priority_raw or 100)))
        except (TypeError,ValueError):priority=100
        is_active=str(active_raw).strip().lower() not in {'0','false','no','off','غیرفعال'}
        visibility=str(_faq_row_value(row,'visibility','دسترسی') or 'public').strip().lower()
        if visibility not in {'public','authenticated','internal'}: visibility='public'
        roles_raw=_faq_row_value(row,'allowed_roles','roles','نقش ها') or ''
        users_raw=_faq_row_value(row,'allowed_user_ids','user_ids','کاربران') or ''
        department=str(_faq_row_value(row,'department','واحد') or '').strip() or None
        result.append({'question':sanitize_answer_text(str(q)),'answer':sanitize_answer_text(str(a)),'aliases':normalize_faq_aliases(aliases),'priority':priority,'is_active':is_active,'visibility':visibility,'allowed_roles':[x.strip() for x in re.split(r'[|,؛;]+',str(roles_raw)) if x.strip()],'allowed_user_ids':[int(x) for x in re.findall(r'\d+',str(users_raw))],'department':department})
    return result


def upsert_faq_rows(items: list[dict[str, Any]], actor_id: int) -> dict[str, int]:
    created=updated=skipped=0;ts=now_iso()
    with get_db() as db:
        for item in items[:FAQ_MAX_ROWS]:
            question=sanitize_answer_text(item.get('question',''));answer=sanitize_answer_text(item.get('answer',''))
            normalized=canonical_question_for_cache(question)
            if len(normalized)<2 or not answer:skipped+=1;continue
            existing=db.execute("SELECT id FROM faqs WHERE normalized_question=?",(normalized,)).fetchone()
            aliases=json.dumps(normalize_faq_aliases(item.get('aliases')),ensure_ascii=False)
            if existing:
                db.execute("""UPDATE faqs SET question=?,answer=?,aliases_json=?,priority=?,is_active=?,visibility=?,allowed_roles_json=?,allowed_user_ids_json=?,department=?,updated_by=?,updated_at=? WHERE id=?""",
                    (question,answer,aliases,100,int(bool(item.get('is_active',True))),'public',json.dumps([],ensure_ascii=False),json.dumps([]),None,actor_id,ts,existing['id']));updated+=1
            else:
                db.execute("""INSERT INTO faqs(id,question,normalized_question,answer,aliases_json,priority,is_active,visibility,allowed_roles_json,allowed_user_ids_json,department,created_by,updated_by,created_at,updated_at) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (str(uuid.uuid4()),question,normalized,answer,aliases,100,int(bool(item.get('is_active',True))),'public',json.dumps([],ensure_ascii=False),json.dumps([]),None,actor_id,actor_id,ts,ts));created+=1
        rebuild_faq_fts(db)
    _FAQ_RESULT_CACHE.clear()
    return {'created':created,'updated':updated,'skipped':skipped,'total':created+updated}


def retrieve_combined(question: str, user: dict[str, Any] | None, integration: bool = False) -> list[dict[str, Any]]:
    training = retrieve_training(question,user,integration)
    documents = _retrieve_document_chunks(question, user, integration=integration)
    for item in documents:
        item.setdefault('source_type', 'document')
        item.setdefault('priority', 0)
    return (training + documents[:RETRIEVAL_TOP_K])[:RETRIEVAL_TOTAL_ITEMS]


def _numeric_claims(text: str) -> set[str]:
    normalized=normalize_text(text)
    return set(re.findall(r"\b\d+(?:[.,]\d+)?(?:\s*(?:درصد|تومان|ریال|روز|ماه|سال|ساعت|دقیقه))?\b",normalized))


def detect_source_conflict(training: list[dict[str, Any]], documents: list[dict[str, Any]]) -> bool:
    """Conservative conflict signal: strong training/document matches with incompatible numeric claims."""
    if not training or not documents:
        return False
    top_t=training[0];top_d=documents[0]
    if float(top_t.get('score') or 0)<TRAINING_STAGE_MIN_SCORE or float(top_d.get('score') or 0)<RETRIEVAL_MEDIUM_CONFIDENCE:
        return False
    t_claims=_numeric_claims(str(top_t.get('answer') or top_t.get('content') or ''))
    d_claims=_numeric_claims(str(top_d.get('content') or ''))
    return bool(t_claims and d_claims and t_claims.isdisjoint(d_claims))


def retrieve_priority_stage(question: str, user: dict[str, Any] | None, integration: bool = False) -> tuple[str, list[dict[str, Any]]]:
    """After FAQ/cache, use authoritative training and supplement it with relevant documents."""
    training = retrieve_training(question,user,integration)
    strong_training=[item for item in training if float(item.get('score') or 0)>=TRAINING_STAGE_MIN_SCORE]
    # Exact/high-confidence manager training is already authoritative and can be
    # returned directly. Skipping the document scan makes this common path fast
    # and keeps it at zero model tokens.
    if DIRECT_TRAINING_ANSWER_ENABLED and strong_training and float(strong_training[0].get('score') or 0)>=DIRECT_TRAINING_MIN_SCORE:
        return 'training',strong_training[:min(3,RETRIEVAL_TOP_K)]
    documents = _retrieve_document_chunks(question,user,integration=integration)
    for item in documents:
        item.setdefault('source_type','document');item.setdefault('priority',0)
    if strong_training:
        selected=strong_training[:max(1,RETRIEVAL_TOP_K//2)]
        # Documents can add context, but training stays first and therefore authoritative.
        selected.extend(documents[:max(0,RETRIEVAL_TOTAL_ITEMS-len(selected))])
        conflict=detect_source_conflict(strong_training,documents)
        if conflict:
            for item in selected:
                item['conflict_detected']=True
            notify_admin_once('source_conflict','تعارض احتمالی میان آموزش مدیر و منبع سازمانی',
                {'question_key':canonical_question_for_cache(question)[:180],'training_ids':[x.get('training_id') for x in strong_training[:3]],'document_ids':[x.get('document_id') for x in documents[:3]]},'warning',24)
        return 'training',selected[:RETRIEVAL_TOTAL_ITEMS]
    if documents:
        best=max(float(item.get('score') or 0) for item in documents)
        # Very weak matches are not presented as organizational evidence. They fall through to labelled self-analysis.
        if best < max(RETRIEVAL_MIN_SCORE, RETRIEVAL_MEDIUM_CONFIDENCE*0.55):
            return 'none',[]
        return 'document',documents[:RETRIEVAL_TOTAL_ITEMS]
    return 'none',[]


_DETAIL_REQUEST_PATTERNS = (
    r"(?:کامل|دقیق|مفصل)\s+(?:توضیح|شرح)\s*(?:بده|دهید|بدین)?",
    r"(?:توضیح|شرح)\s+(?:کامل|دقیق|مفصل)",
    r"با\s+جزئیات(?:\s+(?:توضیح|شرح|بگو|بده))?",
    r"(?:مرحله|قدم)\s+به\s+(?:مرحله|قدم)",
    r"همه\s+(?:جزئیات|مراحل|موارد)\s+را\s+(?:بگو|توضیح بده)",
    r"\bin\s+detail\b|\bdetailed\s+explanation\b|\bexplain\s+fully\b",
)
_CACHE_NOISE_TOKENS = {
    'لطفا','لطفاً','خواهشاً','میشه','میشود','می‌شود','ممکنه','ممکن','است','هست','بگو','بگید',
    'بفرمایید','پاسخ','پاسخ بده','جواب','جواب بده','کن','کنید','توضیح','شرح','کامل','دقیق','مفصل',
}


def is_detailed_request(question: str) -> bool:
    normalized = normalize_text(question)
    return any(re.search(pattern, normalized, flags=re.IGNORECASE) for pattern in _DETAIL_REQUEST_PATTERNS)


def canonical_question_for_cache(question: str) -> str:
    normalized = normalize_text(question)
    for pattern in _DETAIL_REQUEST_PATTERNS:
        normalized = re.sub(pattern, ' ', normalized, flags=re.IGNORECASE)
    normalized = re.sub(r'[؟?!،؛:,.]+', ' ', normalized)
    tokens = [token for token in normalized.split() if token not in _CACHE_NOISE_TOKENS]
    return ' '.join(tokens).strip() or normalized


def sanitize_answer_text(value: str) -> str:
    text = unicodedata.normalize('NFKC', str(value or ''))
    text = text.translate(str.maketrans({'ي':'ی','ى':'ی','ك':'ک','ة':'ه','ۀ':'ه'}))
    text = re.sub(r'[\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff\ufffd]', '', text)
    text = text.replace('\r\n','\n').replace('\r','\n')
    text = text.replace('**','').replace('__','').replace('`','')
    text = re.sub(r'(?m)^\s*[•*]+\s*', '– ', text)
    text = re.sub(r'[ \t]+', ' ', text)
    text = re.sub(r'\s+([،؛:؟!,.])', r'\1', text)
    text = re.sub(r'([،؛:؟!,.])(?=[^\s\n])', r'\1 ', text)
    text = re.sub(r'\n[ \t]+', '\n', text)
    text = re.sub(r'\n{3,}', '\n\n', text)
    return text.strip()



getcontext().prec = 40


def _normalize_math_expression(value: str) -> str:
    return core_normalize_expression(value)


def _decimal_eval_node(node: ast.AST) -> Decimal:
    if isinstance(node,ast.Expression): return _decimal_eval_node(node.body)
    if isinstance(node,ast.Constant) and isinstance(node.value,(int,float)):
        return Decimal(str(node.value))
    if isinstance(node,ast.UnaryOp) and isinstance(node.op,(ast.UAdd,ast.USub)):
        value=_decimal_eval_node(node.operand)
        return value if isinstance(node.op,ast.UAdd) else -value
    if isinstance(node,ast.BinOp):
        left=_decimal_eval_node(node.left);right=_decimal_eval_node(node.right)
        if isinstance(node.op,ast.Add): return left+right
        if isinstance(node.op,ast.Sub): return left-right
        if isinstance(node.op,ast.Mult): return left*right
        if isinstance(node.op,ast.Div):
            if right==0: raise ZeroDivisionError('تقسیم بر صفر مجاز نیست.')
            return left/right
        if isinstance(node.op,ast.Mod):
            if right==0: raise ZeroDivisionError('باقی‌مانده تقسیم بر صفر تعریف نشده است.')
            return left%right
        if isinstance(node.op,ast.Pow):
            if right!=right.to_integral_value() or abs(int(right))>12:
                raise ValueError('توان باید عدد صحیح بین منفی ۱۲ و ۱۲ باشد.')
            return left**int(right)
    raise ValueError('عبارت ریاضی نامعتبر است.')


def safe_decimal_calculate(expression: str) -> Decimal:
    return core_safe_calculate(expression)


def _format_decimal_result(value: Decimal) -> str:
    return core_format_decimal(value)


def apply_verified_calculations(answer: str) -> str:
    """Replace model calculation markers with backend-verified Decimal results."""
    def replace(match: re.Match[str]) -> str:
        expr=match.group(1).strip()
        try:return _format_decimal_result(safe_decimal_calculate(expr))
        except Exception:return 'محاسبه نامعتبر'
    return re.sub(r'\[\[CALC:(.*?)\]\]',replace,answer,flags=re.S)


def direct_math_answer(question: str) -> str | None:
    try:
        calculated=core_calculate_from_question(question)
    except (ValueError,ZeroDivisionError,SyntaxError,OverflowError):
        return None
    if not calculated:return None
    expression,result,label=calculated
    return f'نتیجه {label} «{expression}» برابر با {_format_decimal_result(result)} است.'


def learned_math_answer(question: str) -> tuple[str, list[dict[str, Any]], float] | None:
    with get_db() as db:
        rows=db.execute(
            """SELECT id,name,variables_json AS variables,expression,display_expression,unit
               FROM math_templates WHERE is_active=1 ORDER BY updated_at DESC LIMIT 500"""
        ).fetchall()
    solved=solve_from_templates(question,[dict(row) for row in rows])
    if not solved:
        return None
    values='، '.join(f"{name}: {_format_decimal_result(value)}" for name,value in solved['values'].items())
    unit=f" {solved['unit']}" if solved.get('unit') else ''
    answer=(
        f"نتیجه محاسبه آموزشی «{solved['name']}» برابر با "
        f"{solved['formatted_result']}{unit} است.\nمقادیر استفاده‌شده: {values}"
    )
    source={
        'source_type':'training',
        'document_id':f"math:{solved.get('template_id') or 'template'}",
        'file_name':f"فرمول آموزشی — {solved['name']}",
        'chunk_index':0,
        'score':float(solved['confidence']),
        'confidence':'high',
        'excerpt':answer[:500],
    }
    return answer,[source],float(solved['confidence'])


def _location_cache_key(query: str, city: str = '', province: str = '') -> str:
    normalized='|'.join((normalize_location_text(query),normalize_location_text(city),normalize_location_text(province)))
    return hashlib.sha256(normalized.encode('utf-8')).hexdigest()


def _find_location_cache(query: str, city: str = '', province: str = '') -> dict[str, Any] | None:
    key=_location_cache_key(query,city,province)
    hot=_LOCATION_RESULT_CACHE.get(key)
    if hot is not None:
        with get_db() as db:
            db.execute("UPDATE location_cache SET hit_count=hit_count+1,last_used_at=? WHERE query_key=?",(now_iso(),key))
        return {**hot,'cached':True,'provider_calls':0}
    ts=now_iso()
    with get_db() as db:
        row=db.execute("SELECT result_json FROM location_cache WHERE query_key=? AND expires_at>?",(key,ts)).fetchone()
        if row is None:return None
        db.execute("UPDATE location_cache SET hit_count=hit_count+1,last_used_at=? WHERE query_key=?",(ts,key))
    try:result=json.loads(row['result_json'])
    except (TypeError,json.JSONDecodeError):return None
    if not isinstance(result,dict):return None
    _LOCATION_RESULT_CACHE.set(key,result,ttl_seconds=NESHAN_HOT_CACHE_TTL_SECONDS)
    return {**result,'cached':True,'provider_calls':0}


def _store_location_cache(query: str, city: str, province: str, result: dict[str, Any]) -> None:
    key=_location_cache_key(query,city,province);ts=now_iso()
    expires=(datetime.now(timezone.utc)+timedelta(days=NESHAN_CACHE_TTL_DAYS)).isoformat()
    stored={**result,'cached':False}
    with get_db() as db:
        db.execute(
            """INSERT INTO location_cache(query_key,normalized_query,result_json,created_at,expires_at,last_used_at)
               VALUES(?,?,?,?,?,?) ON CONFLICT(query_key) DO UPDATE SET
               normalized_query=excluded.normalized_query,result_json=excluded.result_json,
               created_at=excluded.created_at,expires_at=excluded.expires_at,last_used_at=excluded.last_used_at""",
            (key,normalize_location_text(query),json.dumps(stored,ensure_ascii=False),ts,expires,ts),
        )
        count=int(db.execute("SELECT COUNT(*) FROM location_cache").fetchone()[0])
        if count>NESHAN_CACHE_MAX_ROWS:
            db.execute(
                "DELETE FROM location_cache WHERE query_key IN (SELECT query_key FROM location_cache ORDER BY last_used_at ASC LIMIT ?)",
                (count-NESHAN_CACHE_MAX_ROWS,),
            )
        db.execute("DELETE FROM location_cache WHERE expires_at<=?",(ts,))
    _LOCATION_RESULT_CACHE.set(key,stored,ttl_seconds=NESHAN_HOT_CACHE_TTL_SECONDS)


def _location_sources(items: list[dict[str, Any]]) -> list[dict[str, Any]]:
    result=[]
    for index,item in enumerate(items):
        latitude=float(item['latitude']);longitude=float(item['longitude'])
        identity=f"{latitude:.6f},{longitude:.6f}"
        result.append({
            'source_type':'location','document_id':f"neshan:{identity}",
            'file_name':f"نشان — {item.get('title') or 'موقعیت'}",'chunk_index':index,
            'score':float(item.get('confidence') or 0.0),'confidence':'high' if float(item.get('confidence') or 0)>=0.8 else 'medium',
            'excerpt':sanitize_answer_text(str(item.get('address') or ''))[:500],
            'title':str(item.get('title') or ''),'address':str(item.get('address') or ''),
            'latitude':latitude,'longitude':longitude,'map_url':str(item.get('map_url') or ''),
            'navigation_url':str(item.get('navigation_url') or ''),'unmatched_term':str(item.get('unmatched_term') or ''),
            'provider':str(item.get('provider') or 'neshan'),
        })
    return result


async def _rewrite_location_query_with_ai(query: str) -> tuple[str, dict[str, Any]]:
    if not NESHAN_AI_QUERY_REWRITE_ENABLED:
        return query,_empty_usage()
    prompt=(
        "متن زیر یک آدرس ناقص یا دارای غلط املایی در ایران است. فقط خود آدرس اصلاح‌شده را در یک خط برگردان. "
        "هیچ شهر، خیابان یا جزئیاتی که از متن قابل استنباط نیست اضافه نکن و توضیح نده.\nآدرس: "+query
    )
    try:
        answer,usage,_=await _generate_ai_text(
            [{'role':'system','content':'ویراستار محافظه‌کار آدرس فارسی هستی؛ فقط آدرس را بازنویسی کن.'},{'role':'user','content':prompt}],
            max_tokens=140,temperature=0.0,route='economy',
        )
        rewritten=extract_location_query(sanitize_answer_text(answer).splitlines()[0][:500])
        if len(rewritten)>=3:return rewritten,usage
    except Exception:
        pass
    return query,_empty_usage()


async def resolve_location_query(query: str, city: str = '', province: str = '') -> dict[str, Any]:
    if not LOCATION_ROUTING_ENABLED:
        raise HTTPException(status_code=503,detail='بخش مسیریابی غیرفعال است.')
    address=extract_location_query(query)
    if len(address)<3:
        raise HTTPException(status_code=400,detail='آدرس کامل‌تری وارد کنید.')
    cached=_find_location_cache(address,city,province)
    if cached:return cached
    if not NESHAN_API_KEY:
        raise HTTPException(status_code=503,detail='کلید NESHAN_API_KEY در Variables تنظیم نشده است.')
    client=_HTTP_CLIENT;owns_client=False
    if client is None:
        client=httpx.AsyncClient(follow_redirects=True);owns_client=True
    usage=_empty_usage();rewritten=address
    try:
        lookup=await lookup_neshan(
            client,api_key=NESHAN_API_KEY,query=address,city=city,province=province,
            geocoding_url=NESHAN_GEOCODING_URL,search_url=NESHAN_SEARCH_URL,use_plus=NESHAN_GEOCODING_PLUS,
            search_enrichment=NESHAN_SEARCH_ENRICHMENT,timeout_seconds=NESHAN_TIMEOUT_SECONDS,max_results=NESHAN_MAX_RESULTS,
        )
        best=max([float(item.get('confidence') or 0) for item in lookup.items] or [0.0])
        if best<NESHAN_MIN_CONFIDENCE and NESHAN_AI_QUERY_REWRITE_ENABLED:
            candidate,rewrite_usage=await _rewrite_location_query_with_ai(address)
            if normalize_location_text(candidate)!=normalize_location_text(address):
                rewritten=candidate;usage=rewrite_usage
                retry=await lookup_neshan(
                    client,api_key=NESHAN_API_KEY,query=rewritten,city=city,province=province,
                    geocoding_url=NESHAN_GEOCODING_URL,search_url=NESHAN_SEARCH_URL,use_plus=NESHAN_GEOCODING_PLUS,
                    search_enrichment=NESHAN_SEARCH_ENRICHMENT,timeout_seconds=NESHAN_TIMEOUT_SECONDS,max_results=NESHAN_MAX_RESULTS,
                )
                retry_best=max([float(item.get('confidence') or 0) for item in retry.items] or [0.0])
                if retry_best>best:
                    lookup=retry
        items=lookup.items
    except NeshanServiceError as exc:
        status=exc.status_code
        if status in {480,483,484,485}:
            detail='کلید نشان معتبر نیست یا سرویس Geocoding برای آن فعال نشده است.'
        elif status in {481,482}:
            detail='سهمیه یا نرخ مجاز API نشان تمام شده است؛ کمی بعد دوباره تلاش کنید.'
        else:detail='سرویس نشان در حال حاضر پاسخ‌گو نیست.'
        raise HTTPException(status_code=503,detail=detail) from exc
    finally:
        if owns_client:await client.aclose()
    result={
        'query':address,'rewritten_query':rewritten if rewritten!=address else None,'items':items,
        'answer':format_location_answer(rewritten,items),'sources':_location_sources(items),
        'cached':False,'provider_calls':lookup.provider_calls,'used_plus':lookup.used_plus,'used_search':lookup.used_search,
        'usage':usage,
    }
    _store_location_cache(address,city,province,result)
    return result


def _context_has_rules_and_exceptions(items: list[dict[str, Any]]) -> bool:
    text=normalize_text(' '.join(str(x.get('content') or x.get('answer') or '') for x in items))
    markers=('تبصره','استثنا','اما','ولی','در صورتی','در صورت','به شرط','مگر','به جز','حداکثر','حداقل','بالاتر','پایین تر','منطقه','شرایط خاص')
    return any(normalize_text(marker) in text for marker in markers)


def _question_requests_self_analysis(question: str) -> bool:
    normalized=normalize_text(question)
    return any(x in normalized for x in ('تحلیل خودت','نظر خودت','بدون منبع','دانش عمومی','خودت بررسی کن'))


def _sentence_chunks(text: str) -> list[str]:
    lines = [line.strip(' -–•\t') for line in text.splitlines() if line.strip()]
    chunks: list[str] = []
    for line in lines:
        parts = re.split(r'(?<=[.!؟!…])\s+', line)
        chunks.extend(part.strip() for part in parts if part.strip())
    return chunks


def format_answer_for_mode(answer: str, detailed: bool) -> str:
    clean = sanitize_answer_text(answer)
    if detailed:
        return clean[:AI_DETAILED_MAX_ANSWER_CHARS].rstrip()
    chunks = _sentence_chunks(clean)
    if not chunks:
        return clean[:AI_DEFAULT_MAX_ANSWER_CHARS].rstrip()
    selected: list[str] = []
    total = 0
    for chunk in chunks:
        candidate = (' '.join(selected + [chunk])).strip()
        if selected and (len(selected) >= 2 or len(candidate) > AI_DEFAULT_MAX_ANSWER_CHARS):
            break
        selected.append(chunk)
        total = len(candidate)
        if total >= AI_DEFAULT_MAX_ANSWER_CHARS:
            break
    result = ' '.join(selected).strip() or clean
    if len(result) > AI_DEFAULT_MAX_ANSWER_CHARS:
        cut = max(result.rfind('؟',0,AI_DEFAULT_MAX_ANSWER_CHARS), result.rfind('.',0,AI_DEFAULT_MAX_ANSWER_CHARS), result.rfind('!',0,AI_DEFAULT_MAX_ANSWER_CHARS))
        if cut >= 80:
            result = result[:cut+1]
    return result.strip()


def cache_access_scope(user: dict[str, Any] | None, integration: bool = False) -> str:
    vis = ','.join(allowed_visibilities(user, integration))
    if user:
        return f"vis={vis};role={user.get('role','user')};user={int(user.get('id') or 0)};dept={normalize_text(user.get('department') or '')}"
    return f"vis={vis};role={'integration' if integration else 'guest'};user=0;dept="


def current_knowledge_signature(access_scope: str) -> str:
    with get_db() as db:
        row=db.execute("SELECT revision FROM knowledge_revision WHERE singleton=1").fetchone()
    revision=int(row['revision']) if row else 0
    payload=f'{ANSWER_CACHE_NAMESPACE}|{access_scope}|{revision}'
    return hashlib.sha256(payload.encode('utf-8')).hexdigest()[:24]


def _cache_similarity(a: str, b: str) -> float:
    if not a or not b:
        return 0.0
    seq = SequenceMatcher(None,a,b).ratio()
    aa = {token for token in a.split() if token not in _PERSIAN_STOPWORDS}
    bb = {token for token in b.split() if token not in _PERSIAN_STOPWORDS}
    jac = len(aa & bb) / len(aa | bb) if aa and bb else 0.0
    return min(seq, jac) if aa != bb else max(seq, jac)


def find_cached_answer(question: str, detailed: bool, user: dict[str, Any] | None, integration: bool = False) -> dict[str, Any] | None:
    if not ANSWER_CACHE_ENABLED:
        return None
    normalized = canonical_question_for_cache(question)
    if len(normalized) < 3:
        return None
    scope = cache_access_scope(user, integration)
    signature = current_knowledge_signature(scope)
    hot_key=(normalized,int(detailed),scope,signature)
    hot=_HOT_ANSWER_CACHE.get(hot_key)
    if hot is not None:
        if hot.get('cache_tier')=='temporary':
            _HOT_ANSWER_CACHE.pop(hot_key)
        else:
            if hot.get('cache_id') is not None:
                with get_db() as db:
                    db.execute("UPDATE answer_cache SET hit_count=hit_count+1,last_used_at=? WHERE id=?",(now_iso(),hot['cache_id']))
            return hot
    now_value = now_iso()
    validity = "(cache_tier='approved' OR (cache_tier='temporary' AND expires_at IS NOT NULL AND expires_at>?))"
    with get_db() as db:
        row = db.execute(
            f"""SELECT * FROM answer_cache WHERE normalized_question=? AND detail_mode=? AND access_scope=?
                AND knowledge_signature=? AND {validity}
                ORDER BY CASE cache_tier WHEN 'approved' THEN 0 ELSE 1 END,id DESC LIMIT 1""",
            (normalized, int(detailed), scope, signature, now_value),
        ).fetchone()
        if row is None and len(normalized) >= 10:
            candidates = db.execute(
                f"""SELECT * FROM answer_cache WHERE detail_mode=? AND access_scope=? AND knowledge_signature=?
                    AND {validity} ORDER BY CASE cache_tier WHEN 'approved' THEN 0 ELSE 1 END,last_used_at DESC LIMIT ?""",
                (int(detailed), scope, signature, now_value, ANSWER_CACHE_FUZZY_CANDIDATES),
            ).fetchall()
            best = None; best_score = 0.0
            for candidate in candidates:
                score = _cache_similarity(normalized, candidate['normalized_question'])
                if score >= ANSWER_CACHE_FUZZY_THRESHOLD and score > best_score:
                    best,best_score=candidate,score
            row=best
        if row is None:
            return None
        db.execute("UPDATE answer_cache SET hit_count=hit_count+1,last_used_at=? WHERE id=?", (now_value,row['id']))
        try:
            sources=json.loads(row['sources_json'] or '[]')
        except json.JSONDecodeError:
            sources=[]
        result={
            'answer':sanitize_answer_text(row['answer']),'sources':sources,
            'model':row['model'] or 'barsan-answer-cache','cache_id':row['id'],
            'cache_tier':row['cache_tier'] or 'approved','expires_at':row['expires_at'],
        }
        ttl=HOT_CACHE_TTL_SECONDS if result['cache_tier']=='approved' else min(HOT_CACHE_TTL_SECONDS,300)
        _HOT_ANSWER_CACHE.set(hot_key,result,ttl_seconds=ttl)
        return result


def store_cached_answer(
    question: str,
    detailed: bool,
    user: dict[str, Any] | None,
    integration: bool,
    answer: str,
    sources: list[dict[str, Any]],
    model: str,
    *,
    cache_tier: str = 'approved',
    approved_by: int | None = None,
) -> None:
    if not ANSWER_CACHE_ENABLED or not answer.strip():
        return
    if cache_tier not in {'approved','temporary'}:
        raise ValueError('cache_tier must be approved or temporary')
    normalized=canonical_question_for_cache(question)
    if len(normalized)<3:return
    scope=cache_access_scope(user,integration);signature=current_knowledge_signature(scope);ts=now_iso()
    expires_at=(datetime.now(timezone.utc)+timedelta(hours=TEMPORARY_CACHE_HOURS)).isoformat() if cache_tier=='temporary' else None
    with get_db() as db:
        db.execute(
            """INSERT INTO answer_cache(normalized_question,sample_question,detail_mode,access_scope,knowledge_signature,
                      answer,sources_json,model,cache_tier,expires_at,approved_by,created_at,last_used_at)
               VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)
               ON CONFLICT(normalized_question,detail_mode,access_scope,knowledge_signature) DO UPDATE SET
               sample_question=excluded.sample_question,answer=excluded.answer,sources_json=excluded.sources_json,
               model=excluded.model,cache_tier=excluded.cache_tier,expires_at=excluded.expires_at,
               approved_by=excluded.approved_by,created_at=excluded.created_at,last_used_at=excluded.last_used_at""",
            (normalized,question,int(detailed),scope,signature,answer,json.dumps(sources,ensure_ascii=False),model,cache_tier,expires_at,approved_by,ts,ts),
        )
        db.execute("DELETE FROM answer_cache WHERE cache_tier='temporary' AND expires_at IS NOT NULL AND expires_at<=?", (ts,))
        for tier,limit in (('approved',APPROVED_CACHE_MAX_ROWS),('temporary',TEMPORARY_CACHE_MAX_ROWS)):
            count=int(db.execute('SELECT COUNT(*) FROM answer_cache WHERE cache_tier=?',(tier,)).fetchone()[0])
            if count>limit:
                db.execute("DELETE FROM answer_cache WHERE id IN (SELECT id FROM answer_cache WHERE cache_tier=? ORDER BY last_used_at ASC LIMIT ?)",(tier,count-limit))
        cache_row=db.execute(
            """SELECT id FROM answer_cache WHERE normalized_question=? AND detail_mode=?
               AND access_scope=? AND knowledge_signature=? LIMIT 1""",
            (normalized,int(detailed),scope,signature),
        ).fetchone()
    if cache_tier=='approved':
        _HOT_ANSWER_CACHE.set(
            (normalized,int(detailed),scope,signature),
            {'answer':sanitize_answer_text(answer),'sources':sources,'model':model,'cache_id':cache_row['id'] if cache_row else None,'cache_tier':cache_tier,'expires_at':expires_at},
            ttl_seconds=HOT_CACHE_TTL_SECONDS,
        )


def record_knowledge_gap(question: str, user_id: int | None) -> None:
    normalized = normalize_text(question)
    if not normalized:
        return
    with get_db() as db:
        db.execute(
            """
            INSERT INTO knowledge_gaps(
                normalized_question, sample_question, occurrence_count,
                status, first_seen, last_seen, last_user_id
            ) VALUES (?, ?, 1, 'open', ?, ?, ?)
            ON CONFLICT(normalized_question) DO UPDATE SET
                occurrence_count = knowledge_gaps.occurrence_count + 1,
                sample_question = excluded.sample_question,
                last_seen = excluded.last_seen,
                last_user_id = excluded.last_user_id
            """,
            (normalized, question, now_iso(), now_iso(), user_id),
        )
        row = db.execute(
            "SELECT id, occurrence_count FROM knowledge_gaps WHERE normalized_question = ?",
            (normalized,),
        ).fetchone()
    if row and row["occurrence_count"] in {KNOWLEDGE_GAP_NOTIFY_THRESHOLD, 5, 10, 20}:
        notify_admin(
            "knowledge_gap",
            "نیاز آموزشی جدید شناسایی شد",
            {"gap_id": row["id"], "question": question, "count": row["occurrence_count"]},
            "warning",
        )


async def _request_json_with_retries(
    *,
    url: str,
    payload: dict[str, Any],
    params: dict[str, str] | None,
    headers: dict[str, str] | None,
    timeout_seconds: float,
    max_retries: int,
    provider_label: str,
    rotate_on_quota: bool = False,
) -> dict[str, Any]:
    timeout = httpx.Timeout(
        timeout_seconds,
        connect=min(20.0, timeout_seconds),
        read=timeout_seconds,
        write=min(30.0, timeout_seconds),
        pool=min(20.0, timeout_seconds),
    )
    retryable_statuses = {408, 409, 425, 429, 500, 502, 503, 504}
    last_error: Exception | None = None
    client=_HTTP_CLIENT
    owns_client=False
    if client is None:
        client=httpx.AsyncClient(timeout=timeout,follow_redirects=True)
        owns_client=True
    try:
        for attempt in range(max_retries + 1):
            try:
                response = await client.post(url, params=params, headers=headers, json=payload, timeout=timeout)
                detail = None
                if response.status_code >= 400:
                    try:
                        body = response.json()
                        error_obj = body.get('error') if isinstance(body,dict) else None
                        detail = (error_obj.get('message') if isinstance(error_obj,dict) else None) or (body.get('message') if isinstance(body,dict) else None) or (body.get('detail') if isinstance(body,dict) else None)
                    except Exception:
                        detail = response.text[:500]
                    detail_text = str(detail or '')
                    limit_markers = ('quota','rate limit','rate_limit','credit','balance','insufficient','exceeded','limit reached','سقف','اعتبار','موجودی','محدودیت')
                    is_key_or_quota_error = response.status_code in {401,402,403,429} or any(marker in detail_text.lower() for marker in limit_markers)
                    if rotate_on_quota and is_key_or_quota_error:
                        retry_after_raw = response.headers.get('retry-after')
                        retry_after_seconds = None
                        try:
                            retry_after_seconds = int(float(retry_after_raw)) if retry_after_raw else None
                        except (TypeError,ValueError):
                            retry_after_seconds = None
                        raise ApiSlotLimitError(response.status_code,detail_text or f'HTTP {response.status_code}',retry_after_seconds)
                if response.status_code in retryable_statuses and attempt < max_retries:
                    retry_after = response.headers.get('retry-after')
                    try:
                        delay = min(12.0, max(0.5, float(retry_after))) if retry_after else min(8.0, 0.75 * (2 ** attempt))
                    except ValueError:
                        delay = min(8.0, 0.75 * (2 ** attempt))
                    await asyncio.sleep(delay)
                    continue
                if response.status_code >= 400:
                    raise HTTPException(
                        status_code=502,
                        detail=f"خطای {provider_label}: HTTP {response.status_code}" + (f" — {detail}" if detail else ""),
                    )
                return response.json()
            except HTTPException:
                raise
            except (httpx.TimeoutException, httpx.NetworkError, httpx.RemoteProtocolError) as exc:
                last_error = exc
                if attempt >= max_retries:
                    break
                await asyncio.sleep(min(8.0, 0.75 * (2 ** attempt)))
    finally:
        if owns_client:
            await client.aclose()
    raise HTTPException(status_code=502, detail=f"ارتباط با {provider_label} پس از چند تلاش برقرار نشد.") from last_error


def _empty_usage() -> dict[str, Any]:
    return {"prompt_tokens":0,"output_tokens":0,"total_tokens":0,"estimated_cost":0.0}


def _add_usage(total: dict[str, Any], current: dict[str, Any]) -> None:
    for key in ("prompt_tokens","output_tokens","total_tokens"):
        total[key]=int(total.get(key,0))+int(current.get(key,0))
    total['estimated_cost']=float(total.get('estimated_cost',0.0))+float(current.get('estimated_cost',0.0) or 0.0)
    for key in ('api_slot','provider_label','model','model_route'):
        if current.get(key) is not None:
            total[key]=current.get(key)


def select_model_route(question: str, stage: str, sources: list[dict[str, Any]], detailed: bool) -> str:
    # Five routes: FAQ/cache, direct training, economy, standard and advanced.
    if stage in {'faq','cache'}:
        return 'zero_token'
    if stage=='training' and sources and float(sources[0].get('score') or 0)>=DIRECT_TRAINING_MIN_SCORE:
        return 'direct_training'
    normalized=normalize_text(question)
    distinct_docs={str(item.get('document_id')) for item in sources}
    complex_request=detailed or len(distinct_docs)>=MODEL_ROUTE_MULTI_SOURCE_THRESHOLD or any(normalize_text(k) in normalized for k in MODEL_ROUTE_COMPLEX_KEYWORDS)
    if complex_request:
        return 'advanced'
    if len(question.split())<=MODEL_ROUTE_SIMPLE_MAX_WORDS and len(sources)<=2 and max([float(x.get('score') or 0) for x in sources] or [0])>=RETRIEVAL_HIGH_CONFIDENCE:
        return 'economy'
    return 'standard'


def _merge_continuation(base: str, continuation: str) -> str:
    base = base.rstrip()
    continuation = continuation.lstrip()
    if not base:
        return continuation
    if not continuation:
        return base
    max_overlap = min(500, len(base), len(continuation))
    for overlap in range(max_overlap, 19, -1):
        if base[-overlap:].strip() == continuation[:overlap].strip():
            return base + continuation[overlap:]
    separator = "" if base.endswith((" ", "\n", "-", "—", "/")) else "\n"
    return base + separator + continuation


async def _generate_ai_text(
    messages: list[dict[str, str]],
    *,
    max_tokens: int,
    temperature: float,
    route: str = 'standard',
) -> tuple[str, dict[str, Any], str]:
    if AI_PROVIDER == "local":
        return "", _empty_usage(), "stop"

    if AI_PROVIDER in OPENAI_COMPATIBLE_PROVIDERS:
        path = AI_CHAT_COMPLETIONS_PATH if AI_CHAT_COMPLETIONS_PATH.startswith('/') else f'/{AI_CHAT_COMPLETIONS_PATH}'
        slots = ordered_available_ai_slots()
        if not slots:
            raise HTTPException(status_code=503,detail='هر چهار API تنظیم‌شده در محدودیت یا توقف موقت هستند. پس از بازشدن سقف یکی از کلیدها دوباره تلاش کنید.')
        last_errors: list[str] = []
        for attempt_index, slot in enumerate(slots,1):
            attempt_started=time.perf_counter()
            try:
                extra_headers={str(k):str(v) for k,v in json.loads(slot.get('extra_headers') or '{}').items()}
            except (json.JSONDecodeError, AttributeError):
                extra_headers={}

            selected_model = slot.get('models',{}).get(route) or slot['model']
            protocol=str(slot.get('protocol') or 'openai').lower()

            async def compatible_request(token_parameter: str, model_name: str = selected_model) -> dict[str, Any]:
                provider_request=build_provider_request(
                    protocol=protocol,base_url=slot['base_url'],path=slot.get('chat_path') if slot.get('chat_path') is not None else path,
                    api_key=slot['api_key'],model=model_name,messages=messages,max_tokens=max_tokens,
                    temperature=temperature,token_parameter=token_parameter,
                    auth_header=slot.get('auth_header') or AI_AUTH_HEADER,
                    auth_scheme=slot.get('auth_scheme') if slot.get('auth_scheme') is not None else AI_AUTH_SCHEME,
                    extra_headers=extra_headers,send_temperature=AI_SEND_TEMPERATURE,
                )
                return await _request_json_with_retries(
                    url=provider_request.url,
                    payload=provider_request.payload,
                    params=provider_request.params,
                    headers=provider_request.headers,
                    timeout_seconds=AI_TIMEOUT_SECONDS,
                    max_retries=AI_MAX_RETRIES,
                    provider_label=f"{slot['label']} (API {slot['slot']})",
                    rotate_on_quota=True,
                )

            configured_token_parameter=str(slot.get('token_parameter') or AI_TOKEN_PARAMETER)
            token_parameters = [configured_token_parameter] if configured_token_parameter != 'auto' else ['max_tokens','max_completion_tokens']
            model_candidates=[selected_model]+([slot['model']] if selected_model!=slot['model'] else [])
            try:
                data=None;compatibility_error: HTTPException | None=None
                for model_candidate in model_candidates:
                    for token_parameter in token_parameters:
                        try:
                            data=await compatible_request(token_parameter,model_candidate)
                            selected_model=model_candidate
                            break
                        except HTTPException as exc:
                            detail_text=str(exc.detail)
                            if any(code in detail_text for code in ('HTTP 400','HTTP 404','HTTP 422')):
                                compatibility_error=exc
                                continue
                            raise
                    if data is not None:
                        break
                if data is None:
                    raise compatibility_error or HTTPException(status_code=502,detail='پارامتر یا مدل سازگار با سرویس پیدا نشد.')
            except ApiSlotLimitError as exc:
                elapsed_ms=int((time.perf_counter()-attempt_started)*1000)
                record_api_call_event(slot=int(slot['slot']),provider_label=slot['label'],model=selected_model,model_route=route,
                    status='limited',http_status=exc.status_code,error_class='quota_or_rate_limit',error_detail=exc.detail,
                    response_ms=elapsed_ms,attempt_index=attempt_index,was_failover=attempt_index>1)
                cooldown = exc.retry_after_seconds or (AI_KEY_RATE_LIMIT_COOLDOWN_SECONDS if exc.status_code == 429 else AI_KEY_QUOTA_COOLDOWN_SECONDS)
                mark_api_slot_blocked(int(slot['slot']),exc.detail,cooldown,'limited')
                last_errors.append(f"API {slot['slot']}: {exc.detail}")
                continue
            except HTTPException as exc:
                elapsed_ms=int((time.perf_counter()-attempt_started)*1000)
                transient=AI_ROTATE_ON_TRANSIENT_ERRORS and any(code in str(exc.detail) for code in ('HTTP 400','HTTP 404','HTTP 408','HTTP 409','HTTP 422','HTTP 425','HTTP 500','HTTP 502','HTTP 503','HTTP 504','ارتباط با'))
                record_api_call_event(slot=int(slot['slot']),provider_label=slot['label'],model=selected_model,model_route=route,
                    status='transient_error' if transient else 'error',http_status=None,error_class='provider_http_error',error_detail=str(exc.detail),
                    response_ms=elapsed_ms,attempt_index=attempt_index,was_failover=attempt_index>1)
                if transient:
                    mark_api_slot_blocked(int(slot['slot']),str(exc.detail),AI_KEY_TRANSIENT_COOLDOWN_SECONDS,'transient_error')
                    last_errors.append(f"API {slot['slot']}: {exc.detail}")
                    continue
                raise

            answer,parsed_usage,finish_reason=parse_provider_response(
                protocol,data,
                text_path=slot.get('response_text_path') or '',
                prompt_tokens_path=slot.get('prompt_tokens_path') or '',
                output_tokens_path=slot.get('output_tokens_path') or '',
                total_tokens_path=slot.get('total_tokens_path') or '',
                finish_reason_path=slot.get('finish_reason_path') or '',
            )
            if not answer:
                elapsed_ms=int((time.perf_counter()-attempt_started)*1000)
                record_api_call_event(slot=int(slot['slot']),provider_label=slot['label'],model=selected_model,model_route=route,
                    status='invalid_response',error_class='empty_content',error_detail='متن پاسخ خالی بود',response_ms=elapsed_ms,
                    attempt_index=attempt_index,was_failover=attempt_index>1)
                mark_api_slot_blocked(int(slot['slot']),'متن پاسخ خالی بود',AI_KEY_TRANSIENT_COOLDOWN_SECONDS,'invalid_response')
                last_errors.append(f"API {slot['slot']}: متن خالی")
                continue
            elapsed_ms=int((time.perf_counter()-attempt_started)*1000)
            record_api_call_event(slot=int(slot['slot']),provider_label=slot['label'],model=selected_model,model_route=route,
                status='success',response_ms=elapsed_ms,attempt_index=attempt_index,was_failover=attempt_index>1)
            mark_api_slot_success(int(slot['slot']))
            prompt_tokens = int(parsed_usage.get("prompt_tokens") or estimate_tokens(json.dumps(messages, ensure_ascii=False)))
            output_tokens = int(parsed_usage.get("output_tokens") or estimate_tokens(answer))
            estimated_cost=(prompt_tokens/1_000_000.0)*float(slot.get('input_cost_per_1m') or 0)+(output_tokens/1_000_000.0)*float(slot.get('output_cost_per_1m') or 0)
            usage = {
                "prompt_tokens":prompt_tokens,"output_tokens":output_tokens,
                "total_tokens":int(parsed_usage.get("total_tokens") or prompt_tokens+output_tokens),
                "api_slot":int(slot['slot']),"provider_label":slot['label'],"model":selected_model,
                "model_route":route,"estimated_cost":round(estimated_cost,8),
            }
            finish_reason = str(finish_reason or "stop").lower()
            if finish_reason in {"max_tokens", "max_output_tokens", "max_completion_tokens", "max_tokens_reached"}:
                finish_reason = "length"
            return answer, usage, finish_reason
        notify_admin('api_pool_exhausted','تمام APIهای هوش مصنوعی در محدودیت یا خطا قرار گرفتند',{'errors':last_errors},'danger')
        raise HTTPException(status_code=503,detail='تمام APIهای هوش مصنوعی فعلاً محدود یا نامتاح هستند؛ سیستم به‌صورت خودکار همه کلیدهای تنظیم‌شده را بررسی کرد.')


    prompt = "\n\n".join(
        f"{('دستور سیستم' if item.get('role') == 'system' else 'دستیار' if item.get('role') == 'assistant' else 'کاربر')}:\n{item.get('content', '')}"
        for item in messages
    )
    payload = {
        "contents": [{"role": "user", "parts": [{"text": prompt}]}],
        "generationConfig": {
            "maxOutputTokens": max_tokens,
            "temperature": temperature,
        },
    }
    data = await _request_json_with_retries(
        url=f"https://generativelanguage.googleapis.com/v1beta/models/{GEMINI_MODEL}:generateContent",
        payload=payload,
        params={"key": GEMINI_API_KEY},
        headers={"Content-Type": "application/json"},
        timeout_seconds=GEMINI_TIMEOUT_SECONDS,
        max_retries=GEMINI_MAX_RETRIES,
        provider_label="Gemini",
    )
    candidates = data.get("candidates") or []
    if not candidates:
        raise HTTPException(status_code=502, detail="Gemini پاسخی برنگرداند.")
    candidate = candidates[0]
    parts = candidate.get("content", {}).get("parts", [])
    answer = "\n".join(str(part.get("text") or "") for part in parts if part.get("text")).strip()
    if not answer:
        raise HTTPException(status_code=502, detail="متن پاسخ Gemini خالی است.")
    meta = data.get("usageMetadata") or {}
    prompt_tokens = int(meta.get("promptTokenCount") or estimate_tokens(prompt))
    output_tokens = int(meta.get("candidatesTokenCount") or estimate_tokens(answer))
    usage = {
        "prompt_tokens":prompt_tokens,"output_tokens":output_tokens,
        "total_tokens":int(meta.get("totalTokenCount") or prompt_tokens+output_tokens),
        "api_slot":0,"provider_label":"Gemini","model":GEMINI_MODEL,"model_route":route,"estimated_cost":0.0,
    }
    finish_reason = str(candidate.get("finishReason") or "STOP").lower()
    if finish_reason in {"max_tokens", "max_output_tokens"}:
        finish_reason = "length"
    return answer, usage, finish_reason


def _looks_incomplete(answer: str) -> bool:
    value = answer.rstrip()
    if not value:
        return True
    if value.endswith((".", "؟", "!", "…", ")", "]", "}", "»")):
        return False
    if len(value) < 25:
        return True
    tail = normalize_text(value[-90:]).split()
    unfinished_words = {"و", "یا", "اما", "ولی", "زیرا", "چون", "که", "همچنین", "سپس", "بنابراین", "شامل"}
    return bool(tail and tail[-1] in unfinished_words) or value.endswith((":", "،", ",", "-", "—"))


def _should_expand_answer(question: str, answer: str, context_items: list[dict[str, Any]]) -> bool:
    if not AI_ENFORCE_DETAILED_ANSWER:
        return False
    context_chars = sum(len(str(item.get('content') or '')) for item in context_items)
    return (
        _looks_incomplete(answer)
        or (len(answer.strip()) < AI_MIN_RESPONSE_CHARS and context_chars >= 1400 and len(search_tokens(question)) >= 2)
    )


async def ask_ai(question: str, context_items: list[dict[str, Any]], detailed: bool = False, route: str = 'standard', memory: str = '') -> tuple[str, dict[str, Any]]:
    if not context_items:
        return "پاسخ این پرسش در منابع و آموزش‌های فعال موجود نیست.", _empty_usage()

    training_items = sorted(
        [item for item in context_items if item.get("source_type") == "training"],
        key=lambda item: (float(item.get('score',0)),int(item.get('priority',0))), reverse=True,
    )
    document_items = sorted(
        [item for item in context_items if item.get("source_type") != "training"],
        key=lambda item: float(item.get('score',0)), reverse=True,
    )

    if DIRECT_TRAINING_ANSWER_ENABLED and training_items and training_items[0]["score"] >= DIRECT_TRAINING_MIN_SCORE:
        canonical_answer = str(training_items[0]["answer"]).strip()
        if detailed or len(canonical_answer) <= AI_DEFAULT_MAX_ANSWER_CHARS * 2:
            answer = format_answer_for_mode(canonical_answer, detailed)
            usage=_empty_usage();usage.update({'model_route':'direct_training','provider_label':'Barsan knowledge','model':'barsan-training-direct-zero-token'})
            return answer, usage

    # Accuracy is prioritized over extreme brevity: include enough neighboring
    # source material to retain the general rule together with its exceptions.
    item_limit = min(RETRIEVAL_TOTAL_ITEMS, 14 if detailed else 10)
    char_limit = min(RETRIEVAL_MAX_CONTEXT_CHARS, 30000 if detailed else 22000)
    selected: list[dict[str, Any]] = []
    used_chars = 0
    # Training is authoritative, then the strongest document chunks.
    for item in (training_items + document_items):
        if len(selected) >= item_limit or used_chars >= char_limit:
            break
        content = sanitize_answer_text(str(item.get('content') or ''))
        if not content:
            continue
        remaining = char_limit-used_chars
        if len(content) > remaining:
            content = content[:remaining].rsplit(' ',1)[0].rstrip() or content[:remaining]
        clone = dict(item)
        clone['content'] = content
        selected.append(clone)
        used_chars += len(content)

    training_context = '\n'.join(f"[آموزش {i}] {item['content']}" for i,item in enumerate([x for x in selected if x.get('source_type')=='training'],1))
    document_context = '\n'.join(f"[منبع {i}] {item['content']}" for i,item in enumerate([x for x in selected if x.get('source_type')!='training'],1))
    response_rule = (
        "کاربر صریحاً توضیح کامل خواسته است. همه قواعد، شروط، تبصره‌ها و استثناهای مرتبط را ساختاریافته و بدون رونویسی مطالب نامرتبط توضیح بده."
        if detailed else
        "پاسخ را فشرده و معمولاً در یک یا دو جمله بده؛ اما برای کوتاه‌کردن، شرط یا تبصره مرتبط را حذف نکن. ابتدا قاعده عمومی را بگو و سپس استثنا یا شرایط خاص را با «اما» یا «در شرایط...» اضافه کن."
    )
    system_prompt = f"""شما دستیار سازمانی بارسان هستید و پاسخ باید فقط از شواهد ارائه‌شده ساخته شود.
اولویت: آموزش فعال مدیر، سپس فایل‌های سازمان و متن استخراج‌شده از تصاویر PDF.
{response_rule}
قوانین قطعی:
1) مقدار یا حکم استثنایی را به‌جای قاعده عمومی معرفی نکن.
2) اگر منبع یک مقدار اصلی و یک مقدار مشروط دارد، هر دو را همراه شرط دقیق اعلام کن.
3) اعداد، واحدها، نام مناطق، محدودیت‌ها، «حداقل/حداکثر»، تبصره و استثنا را عیناً حفظ کن.
4) برای هر جمع، تفریق، ضرب یا تقسیم، عبارت را با اعداد انگلیسی داخل [[CALC:...]] بنویس تا سامانه نتیجه را قطعی محاسبه کند؛ خودت نتیجه را حدس نزن.
5) هیچ ادعایی خارج از منابع اضافه نکن و متن را کامل تمام کن.
اگر پاسخ در منابع نیست، فقط بگو: «پاسخ این پرسش در منابع موجود نیست.»""".strip()
    sections = [f"سؤال: {question}"]
    if memory:
        sections.append(f"زمینه کوتاه مکالمه قبلی (فقط برای رفع ارجاع‌های مبهم):\n{memory}")
    if training_context:
        sections.append(f"آموزش مدیر:\n{training_context}")
    if document_context:
        sections.append(f"بخش‌های مرتبط منابع:\n{document_context}")
    user_prompt = '\n\n'.join(sections)

    if AI_PROVIDER == "local":
        raw = training_items[0]["answer"] if training_items else document_items[0]["content"]
        answer = format_answer_for_mode(str(raw), detailed)
        usage = {"prompt_tokens":0,"output_tokens":0,"total_tokens":0}
        return answer, usage

    messages = [{"role":"system","content":system_prompt},{"role":"user","content":user_prompt}]
    max_tokens = active_max_completion_tokens(detailed)
    answer, first_usage, finish_reason = await _generate_ai_text(messages,max_tokens=max_tokens,temperature=active_temperature(),route=route)
    total_usage = _empty_usage(); _add_usage(total_usage,first_usage)

    continuation_rounds = 0
    while (finish_reason == "length" or _looks_incomplete(answer)) and continuation_rounds < AI_CONTINUATION_ROUNDS:
        continuation_rounds += 1
        continuation_messages = [
            {"role":"system","content":"فقط ادامه کوتاه و دقیق جمله نیمه‌تمام را تولید کن؛ متن قبلی یا منابع را تکرار نکن."},
            {"role":"user","content":f"سؤال اصلی: {question}\nانتهای پاسخ قبلی: {answer[-1200:]}"},
        ]
        extra,extra_usage,finish_reason = await _generate_ai_text(
            continuation_messages,max_tokens=min(max_tokens,700),temperature=active_temperature(),route=route
        )
        answer = _merge_continuation(answer,extra); _add_usage(total_usage,extra_usage)

    if finish_reason == "length" or _looks_incomplete(answer):
        raise HTTPException(status_code=502,detail="پاسخ مدل کامل نشد؛ دوباره تلاش کنید.")

    # A second evidence check is used when the source contains numeric claims or
    # conditional rules. It prevents an exception from replacing the base rule.
    source_blob='\n'.join(str(item.get('content') or '') for item in selected)
    needs_verification=_context_has_rules_and_exceptions(selected) or bool(re.search(r'\d|[۰-۹]',source_blob))
    if SOURCE_ANSWER_VERIFICATION and needs_verification:
        verify_messages=[
            {"role":"system","content":"پاسخ پیشنهادی را فقط با متن منابع تطبیق بده. قاعده عمومی را اول، سپس همه شرط‌ها و استثناهای مرتبط را کوتاه بیاور. عدد، واحد یا شرطی را حذف یا جابه‌جا نکن. اگر محاسبه لازم است از [[CALC:expression]] استفاده کن. فقط نسخه اصلاح‌شده پاسخ را بده."},
            {"role":"user","content":f"سؤال: {question}\n\nمنابع:\n{source_blob[:RETRIEVAL_MAX_CONTEXT_CHARS]}\n\nپاسخ پیشنهادی:\n{answer}"},
        ]
        try:
            checked,checked_usage,checked_finish=await _generate_ai_text(verify_messages,max_tokens=SOURCE_VERIFICATION_MAX_TOKENS,temperature=0.0,route=route)
            _add_usage(total_usage,checked_usage)
            if checked_finish!='length' and checked.strip() and not _looks_incomplete(checked):
                answer=checked.strip()
        except Exception:
            pass

    answer = apply_verified_calculations(format_answer_for_mode(answer,detailed))
    if detailed and AI_ENFORCE_DETAILED_ANSWER and _should_expand_answer(question,answer,selected):
        revision_messages = messages + [
            {"role":"assistant","content":answer},
            {"role":"user","content":"فقط نکات مرتبطی را که از منابع جا افتاده اضافه کن؛ از تکرار و رونویسی کامل منبع خودداری کن."},
        ]
        revised,revised_usage,revised_finish = await _generate_ai_text(
            revision_messages,max_tokens=max_tokens,temperature=active_temperature(),route=route
        )
        _add_usage(total_usage,revised_usage)
        if revised_finish != 'length' and not _looks_incomplete(revised):
            answer = apply_verified_calculations(format_answer_for_mode(revised,True))
    return answer.strip(),total_usage


async def ask_ai_without_sources(question: str, detailed: bool = False, route: str = 'advanced', memory: str = '') -> tuple[str, dict[str, Any]]:
    if not SELF_ANALYSIS_ENABLED:
        return "پاسخ این پرسش در سؤالات متداول، کش، آموزش‌ها و منابع موجود نیست.", _empty_usage()
    response_rule = (
        "کاربر توضیح کامل خواسته است؛ تحلیل را مرحله‌بندی‌شده، روشن و بدون ادعای قطعیت بی‌دلیل بنویس."
        if detailed else
        "تحلیل را در یک یا حداکثر دو جمله مستقیم و کاربردی ارائه کن."
    )
    system_prompt = f"""شما دستیار سازمانی بارسان هستید. هیچ پاسخ مرتبطی در داده‌های سازمان پیدا نشده است.
{response_rule}
از دانش عمومی خود تحلیل کن، مرز اطمینان و فرض‌ها را رعایت کن، فارسی روان بنویس و متن را کامل تمام کن.
عبارت «تحلیل خودم /» را ننویس؛ سامانه آن را اضافه می‌کند.""".strip()
    user_content=question + (f"\n\nزمینه کوتاه مکالمه قبلی:\n{memory}" if memory else '')
    messages=[{"role":"system","content":system_prompt},{"role":"user","content":user_content}]
    max_tokens=active_max_completion_tokens(detailed)
    answer,usage,finish=await _generate_ai_text(messages,max_tokens=max_tokens,temperature=active_temperature(),route=route)
    rounds=0
    while (finish=='length' or _looks_incomplete(answer)) and rounds<AI_CONTINUATION_ROUNDS:
        rounds+=1
        continuation_messages=[{"role":"system","content":"فقط جمله نیمه‌تمام را ادامه بده؛ متن قبلی را تکرار نکن."},{"role":"user","content":f"سؤال: {question}\nانتهای پاسخ: {answer[-1200:]}"}]
        extra,extra_usage,finish=await _generate_ai_text(continuation_messages,max_tokens=min(max_tokens,700),temperature=active_temperature(),route=route)
        answer=_merge_continuation(answer,extra);_add_usage(usage,extra_usage)
    if finish=='length' or _looks_incomplete(answer):
        raise HTTPException(status_code=502,detail='تحلیل مدل کامل نشد؛ دوباره تلاش کنید.')
    body=format_answer_for_mode(answer,detailed)
    return f"تحلیل خودم / {body}",usage



RESPONSE_SECTION_META: dict[str, dict[str, Any]] = {
    'location': {
        'label': 'مسیریابی نشان',
        'description': 'موقعیت آدرس با API نشان، رتبه‌بندی محلی و کش اختصاصی پیدا شده است.',
        'zero_token_expected': True,
    },
    'faq': {
        'label': 'سؤالات متداول',
        'description': 'پاسخ قطعی از بانک FAQ؛ بدون فراخوانی هوش مصنوعی و بدون مصرف توکن.',
        'zero_token_expected': True,
    },
    'cache': {
        'label': 'کش پاسخ‌های قبلی',
        'description': 'پاسخ ذخیره‌شده سؤال تکراری؛ بدون مراجعه دوباره به مدل و منابع.',
        'zero_token_expected': True,
    },
    'training': {
        'label': 'آموزش مدیر',
        'description': 'پاسخ با اولویت آموزش‌های فعال مدیر یا ادمین تولید شده است.',
        'zero_token_expected': False,
    },
    'resources': {
        'label': 'منابع بارگذاری‌شده',
        'description': 'پاسخ بر اساس قطعات مرتبط فایل‌ها و جزوات سازمان تولید شده است.',
        'zero_token_expected': False,
    },
    'self_analysis': {
        'label': 'تحلیل خود مدل',
        'description': 'در FAQ، کش، آموزش و منابع پاسخ معتبری پیدا نشده و مدل تحلیل مستقل ارائه کرده است.',
        'zero_token_expected': False,
    },
    'knowledge_gap': {
        'label': 'بدون پاسخ سازمانی',
        'description': 'پاسخ معتبر سازمانی پیدا نشده یا تحلیل مستقل غیرفعال بوده است.',
        'zero_token_expected': True,
    },
    'other': {
        'label': 'سایر',
        'description': 'وضعیت قدیمی یا خارج از مسیرهای استاندارد پاسخ‌گویی.',
        'zero_token_expected': False,
    },
}


def _safe_sources(value: Any) -> list[dict[str, Any]]:
    if isinstance(value, list):
        return [item for item in value if isinstance(item, dict)]
    if isinstance(value, str):
        try:
            parsed=json.loads(value or '[]')
            return [item for item in parsed if isinstance(item, dict)] if isinstance(parsed,list) else []
        except (TypeError,json.JSONDecodeError):
            return []
    return []


def response_section_key(status: str | None, model: str | None = None, sources: Any = None) -> str:
    normalized=(status or '').strip().lower()
    model_name=(model or '').strip().lower()
    source_types={str(item.get('source_type') or '').strip().lower() for item in _safe_sources(sources)}
    if normalized in {'location_hit','location_cache_hit','location_not_found'} or 'neshan' in model_name or 'location' in source_types:
        return 'location'
    if normalized=='faq_hit' or 'faq-zero-token' in model_name or 'faq' in source_types:
        return 'faq'
    if normalized=='cache_hit' or 'answer-cache' in model_name:
        return 'cache'
    if normalized=='training_answer' or 'training' in model_name or 'training' in source_types:
        return 'training'
    if normalized in {'self_analysis'} or 'analysis' in source_types:
        return 'self_analysis'
    if normalized in {'knowledge_gap','unanswered','escalated'}:
        return 'knowledge_gap'
    if normalized=='answered' or 'document' in source_types:
        return 'resources'
    return 'other'


def response_source_names(sources: Any, limit: int = 4) -> list[str]:
    names=[]
    for item in _safe_sources(sources):
        raw_name=str(item.get('file_name') or '').strip()
        name=re.sub(r'[\u200e\u200f\u202a-\u202e\u2066-\u2069]', '', raw_name)
        name=re.sub(r'\s+', ' ', name).strip()
        if name and name not in names:
            names.append(name)
        if len(names)>=limit:
            break
    return names


def response_section_details(status: str | None, model: str | None = None, sources: Any = None, total_tokens: int = 0) -> dict[str, Any]:
    key=response_section_key(status,model,sources)
    meta=RESPONSE_SECTION_META[key]
    source_names=response_source_names(sources)
    return {
        'response_section':key,
        'response_section_label':meta['label'],
        'response_section_description':meta['description'],
        'response_source_names':source_names,
        'zero_token':int(total_tokens or 0)==0,
    }


def response_source_stats(days: int = 30) -> dict[str, Any]:
    days=max(1,min(int(days),3650))
    start_iso=(datetime.now(timezone.utc)-timedelta(days=days-1)).isoformat()
    with get_db() as db:
        rows=db.execute(
            """SELECT status,model,sources_json,total_tokens,response_ms
               FROM messages WHERE role='assistant' AND created_at>=?""",
            (start_iso,),
        ).fetchall()
    aggregates={key:{
        'key':key,'label':meta['label'],'description':meta['description'],
        'value':0,'percentage':0.0,'total_tokens':0,'zero_token_count':0,
        'zero_token_percentage':0.0,'avg_response_ms':0,
    } for key,meta in RESPONSE_SECTION_META.items()}
    response_ms_sum={key:0 for key in aggregates}
    response_ms_count={key:0 for key in aggregates}
    for row in rows:
        key=response_section_key(row['status'],row['model'],row['sources_json'])
        bucket=aggregates[key]
        bucket['value']+=1
        tokens=int(row['total_tokens'] or 0)
        bucket['total_tokens']+=tokens
        if tokens==0:
            bucket['zero_token_count']+=1
        if row['response_ms'] is not None:
            response_ms_sum[key]+=int(row['response_ms'] or 0)
            response_ms_count[key]+=1
    total=sum(item['value'] for item in aggregates.values())
    zero_token_total=sum(item['zero_token_count'] for item in aggregates.values())
    ordered=[]
    for key in ('location','faq','cache','training','resources','self_analysis','knowledge_gap','other'):
        item=aggregates[key]
        item['percentage']=round((item['value']/total*100) if total else 0.0,1)
        item['zero_token_percentage']=round((item['zero_token_count']/item['value']*100) if item['value'] else 0.0,1)
        item['avg_response_ms']=round(response_ms_sum[key]/response_ms_count[key]) if response_ms_count[key] else 0
        if item['value']:
            ordered.append(item)
    return {
        'days':days,
        'total_answers':total,
        'zero_token_answers':zero_token_total,
        'zero_token_percentage':round((zero_token_total/total*100) if total else 0.0,1),
        'ai_assisted_answers':max(0,total-zero_token_total),
        'ai_assisted_percentage':round(((total-zero_token_total)/total*100) if total else 0.0,1),
        'items':ordered,
    }

def provider_usage_dashboard(days: int = 30) -> dict[str, Any]:
    days=max(1,min(int(days),3650))
    start=(datetime.now(timezone.utc)-timedelta(days=days-1)).isoformat()
    with get_db() as db:
        slot_rows=db.execute("""SELECT COALESCE(api_slot,0) api_slot,COALESCE(provider_label,'') provider_label,
            SUM(prompt_tokens) prompt_tokens,SUM(output_tokens) output_tokens,SUM(total_tokens) total_tokens,
            SUM(estimated_cost) estimated_cost,COUNT(*) request_count,
            CAST(COALESCE(AVG(response_ms),0) AS INTEGER) avg_response_ms
            FROM usage_events WHERE created_at>=? GROUP BY COALESCE(api_slot,0),COALESCE(provider_label,'')""",(start,)).fetchall()
        route_rows=db.execute("""SELECT COALESCE(model_route,'unknown') model_route,COUNT(*) request_count,
            SUM(total_tokens) total_tokens,SUM(estimated_cost) estimated_cost
            FROM usage_events WHERE created_at>=? GROUP BY COALESCE(model_route,'unknown') ORDER BY request_count DESC""",(start,)).fetchall()
        daily=db.execute("""SELECT substr(created_at,1,10) day,SUM(total_tokens) total_tokens,SUM(estimated_cost) estimated_cost,COUNT(*) request_count
            FROM usage_events WHERE created_at>=? GROUP BY substr(created_at,1,10) ORDER BY day""",(start,)).fetchall()
        attempt_rows=db.execute("""SELECT COALESCE(slot,0) slot,COUNT(*) attempts,
            SUM(CASE WHEN status='success' THEN 1 ELSE 0 END) successful_attempts,
            SUM(CASE WHEN status!='success' THEN 1 ELSE 0 END) failed_attempts,
            SUM(CASE WHEN was_failover=1 AND status='success' THEN 1 ELSE 0 END) failover_successes,
            SUM(CASE WHEN status='limited' THEN 1 ELSE 0 END) limit_hits
            FROM api_call_events WHERE created_at>=? GROUP BY COALESCE(slot,0)""",(start,)).fetchall()
    by_slot={int(row['api_slot']):dict(row) for row in slot_rows}
    attempts_by_slot={int(row['slot']):dict(row) for row in attempt_rows}
    configs={int(item['slot']):item for item in configured_ai_slots()}
    pool=api_pool_public_status();states={int(item['slot']):item for item in pool['slots']}
    items=[]
    for slot in range(1,5):
        cfg=configs.get(slot);row=by_slot.get(slot,{});attempt=attempts_by_slot.get(slot,{})
        spent=round(float(row.get('estimated_cost') or 0.0),8)
        credit=float(cfg.get('credit_amount') or 0.0) if cfg else 0.0
        items.append({
            'slot':slot,'configured':bool(cfg),'provider':cfg.get('label') if cfg else None,
            'model':cfg.get('model') if cfg else None,'status':states.get(slot,{}).get('status','empty'),
            'prompt_tokens':int(row.get('prompt_tokens') or 0),'output_tokens':int(row.get('output_tokens') or 0),
            'total_tokens':int(row.get('total_tokens') or 0),'request_count':int(row.get('request_count') or 0),
            'avg_response_ms':int(row.get('avg_response_ms') or 0),'estimated_cost':spent,
            'configured_credit':credit,'estimated_remaining_credit':round(max(0.0,credit-spent),8) if credit>0 else None,
            'currency':cfg.get('credit_currency') if cfg else None,
            'success_count':int(states.get(slot,{}).get('success_count') or 0),
            'failure_count':int(states.get(slot,{}).get('failure_count') or 0),
            'attempts':int(attempt.get('attempts') or 0),'successful_attempts':int(attempt.get('successful_attempts') or 0),
            'failed_attempts':int(attempt.get('failed_attempts') or 0),'failover_successes':int(attempt.get('failover_successes') or 0),
            'limit_hits':int(attempt.get('limit_hits') or 0),
            'blocked_until':states.get(slot,{}).get('blocked_until'),
        })
    zero=by_slot.get(0,{})
    return {
        'days':days,'items':items,
        'zero_token_events':int(zero.get('request_count') or 0),
        'total_tokens':sum(item['total_tokens'] for item in items),
        'estimated_cost':round(sum(item['estimated_cost'] for item in items),8),
        'provider_attempts':sum(item['attempts'] for item in items),
        'provider_failures':sum(item['failed_attempts'] for item in items),
        'successful_failovers':sum(item['failover_successes'] for item in items),
        'limit_hits':sum(item['limit_hits'] for item in items),
        'routes':[dict(row) for row in route_rows],
        'daily':[dict(row) for row in daily],
        'credit_note':'اعتبار نمایش‌داده‌شده بر اساس مقدار تنظیم‌شده در Variables و هزینه تخمینی هر یک میلیون توکن است؛ موجودی زنده فقط در صورت ارائه API استاندارد توسط سرویس‌دهنده قابل دریافت است.',
    }


def feedback_quality_dashboard(days: int = 30) -> dict[str, Any]:
    days=max(1,min(int(days),3650));start=(datetime.now(timezone.utc)-timedelta(days=days-1)).isoformat()
    with get_db() as db:
        rows=db.execute("SELECT rating,COUNT(*) value FROM answer_feedback WHERE created_at>=? GROUP BY rating",(start,)).fetchall()
    counts={row['rating']:int(row['value']) for row in rows};total=sum(counts.values())
    positive=counts.get('correct',0)
    return {'days':days,'total':total,'correct_percentage':round(positive/total*100,1) if total else 0.0,'items':counts}


def public_source_items(sources: list[dict[str, Any]]) -> list[dict[str, Any]]:
    result=[]
    for source in sources:
        result.append({
            'source_type':source.get('source_type','document'),
            'document_id':source.get('document_id') or source.get('training_id') or source.get('faq_id') or 'unknown',
            'file_name':source.get('file_name') or 'منبع',
            'chunk_index':int(source.get('chunk_index') or 0),
            'score':float(source.get('score') or 0),
            'confidence':source.get('confidence'),
            'lexical_score':float(source.get('lexical_score') or 0),
            'semantic_score':float(source.get('semantic_score') or 0),
            'conflict_detected':bool(source.get('conflict_detected')),
            'excerpt':sanitize_answer_text(source.get('excerpt') or source.get('content') or source.get('answer') or '')[:500],
        })
    return result


def needs_conversation_memory(question: str) -> bool:
    normalized=normalize_text(question)
    markers=('این','آن','اون','مورد قبل','مورد دوم','ادامه','بیشتر توضیح','همون','همین','قبلی','منظورت')
    return CONVERSATION_MEMORY_ENABLED and (len(question.split())<=8 or any(normalize_text(x) in normalized for x in markers))


def conversation_memory(conversation_id: str | None, question: str) -> str:
    if not conversation_id or not needs_conversation_memory(question) or CONVERSATION_MEMORY_MESSAGES<=0:
        return ''
    with get_db() as db:
        rows=db.execute(
            "SELECT role,content FROM messages WHERE conversation_id=? ORDER BY created_at DESC LIMIT ?",
            (conversation_id,CONVERSATION_MEMORY_MESSAGES),
        ).fetchall()
    parts=[];used=0
    for row in reversed(rows):
        content=sanitize_answer_text(row['content'])
        remaining=CONVERSATION_MEMORY_MAX_CHARS-used
        if remaining<=0:break
        content=content[:remaining]
        parts.append(('کاربر' if row['role']=='user' else 'دستیار')+': '+content)
        used+=len(content)
    return '\n'.join(parts)


def save_message(
    conversation_id: str,
    role: str,
    content: str,
    sources: list[dict[str, Any]] | None = None,
    model: str | None = None,
    response_ms: int | None = None,
    status: str = "answered",
    usage: dict[str, Any] | None = None,
) -> str:
    message_id = str(uuid.uuid4())
    usage = usage or {}
    source_rows = sources or []
    confidence = max((float(item.get("score") or 0.0) for item in source_rows), default=0.0)
    with get_db() as db:
        db.execute(
            """
            INSERT INTO messages(
                id, conversation_id, role, content, sources_json, model,
                response_ms, status, prompt_tokens, output_tokens,
                total_tokens, source_count, api_slot, model_route,
                estimated_cost, confidence_score, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                message_id,
                conversation_id,
                role,
                content,
                json.dumps(source_rows, ensure_ascii=False),
                model,
                response_ms,
                status,
                int(usage.get("prompt_tokens", 0)),
                int(usage.get("output_tokens", 0)),
                int(usage.get("total_tokens", 0)),
                len(source_rows),
                int(usage.get("api_slot")) if usage.get("api_slot") is not None else None,
                str(usage.get("model_route") or ("zero_token" if role == "assistant" and not usage.get("total_tokens") else "")),
                float(usage.get("estimated_cost") or 0.0),
                confidence,
                now_iso(),
            ),
        )
        db.execute("UPDATE conversations SET updated_at = ? WHERE id = ?", (now_iso(), conversation_id))
    return message_id


async def process_chat(
    *,
    message: str,
    conversation_id: str | None,
    user: dict[str, Any] | None,
    external_user_id: str | None,
    integration: bool,
    rate_identity: str | None = None,
    rate_per_minute: int | None = None,
    rate_daily: int = 0,
    rate_monthly: int = 0,
) -> dict[str, Any]:
    if not system_setting_bool("chat_enabled", True):
        raise HTTPException(status_code=503,detail=system_setting("maintenance_message", "سرویس پاسخ‌گویی موقتاً متوقف است."))
    identity = rate_identity or (f"user:{user['id']}" if user else f"external:{external_user_id}")
    enforce_rate_limit(identity, per_minute=rate_per_minute, daily_limit=rate_daily, monthly_limit=rate_monthly)
    quota_reserved=False
    try:
        quota_reserved=reserve_question_quota(user)
        if conversation_id:
            ensure_conversation_access(conversation_id,user,external_user_id)
        else:
            conversation_id = create_conversation(user["id"] if user else None,external_user_id,message[:80])
        memory=conversation_memory(conversation_id,message)
        save_message(conversation_id,"user",message,status="asked")
        started = time.perf_counter()
        detailed = is_detailed_request(message)

        # Address intelligence runs before arithmetic so postal fragments such as
        # "پلاک ۱۲/۳" are never mistaken for a division expression.
        if is_location_request(message):
            location=await resolve_location_query(message)
            usage=location.get('usage') or _empty_usage();duration_ms=int((time.perf_counter()-started)*1000)
            sources=location.get('sources') or [];answer=location['answer']
            cached=bool(location.get('cached'));status='location_cache_hit' if cached else ('location_hit' if sources else 'location_not_found')
            model_name='barsan-neshan-cache-zero-token' if cached else ('barsan-neshan-ai-normalized' if usage.get('total_tokens') else 'barsan-neshan-zero-token')
            assistant_message_id=save_message(conversation_id,'assistant',answer,sources,model_name,duration_ms,status,usage)
            record_usage(user_id=user['id'] if user else None,external_user_id=external_user_id,event_type=status,usage=usage,model=model_name,response_ms=duration_ms)
            return {
                'conversation_id':conversation_id,'assistant_message_id':assistant_message_id,'answer':answer,'sources':sources,
                'location_results':location.get('items') or [],'model':model_name,'response_ms':duration_ms,'usage':usage,
                'status':status,'response_section':'location','response_section_label':RESPONSE_SECTION_META['location']['label'],
                'response_source_names':response_source_names(sources),'confidence_score':max([float(x.get('score') or 0) for x in sources] or [0.0]),
                'cached':cached,'cache_tier':'location','model_route':'location_cache' if cached else 'neshan_geocoding',
                'zero_token':int(usage.get('total_tokens') or 0)==0,'detailed':detailed,
                'location_provider_calls':int(location.get('provider_calls') or 0),'quota':question_quota_snapshot(user['id'] if user else None),
            }

        learned_math=learned_math_answer(message)
        if learned_math:
            math_answer,math_sources,confidence=learned_math
            usage=_empty_usage();duration_ms=int((time.perf_counter()-started)*1000)
            model_name='barsan-learned-formula-zero-token'
            assistant_message_id=save_message(conversation_id,'assistant',math_answer,math_sources,model_name,duration_ms,'calculator',usage)
            record_usage(user_id=user['id'] if user else None,external_user_id=external_user_id,event_type='calculator',usage=usage,model=model_name,response_ms=duration_ms)
            return {'conversation_id':conversation_id,'assistant_message_id':assistant_message_id,'answer':math_answer,'sources':math_sources,'model':model_name,'response_ms':duration_ms,'usage':usage,'status':'calculator','response_section':'training','response_section_label':'فرمول آموزش‌داده‌شده','response_source_names':response_source_names(math_sources),'confidence_score':confidence,'cached':False,'cache_tier':'approved','model_route':'learned_deterministic_math','zero_token':True,'detailed':detailed,'quota':question_quota_snapshot(user['id'] if user else None)}

        # Deterministic arithmetic route. Pure calculations never rely on a language
        # model, so addition/subtraction/multiplication/division are reproducible.
        math_answer=direct_math_answer(message)
        if math_answer:
            usage=_empty_usage();duration_ms=int((time.perf_counter()-started)*1000)
            model_name='barsan-deterministic-calculator-zero-token'
            assistant_message_id=save_message(conversation_id,'assistant',math_answer,[],model_name,duration_ms,'calculator',usage)
            record_usage(user_id=user['id'] if user else None,external_user_id=external_user_id,event_type='calculator',usage=usage,model=model_name,response_ms=duration_ms)
            return {'conversation_id':conversation_id,'assistant_message_id':assistant_message_id,'answer':math_answer,'sources':[],'model':model_name,'response_ms':duration_ms,'usage':usage,'status':'calculator','response_section':'other','response_section_label':'محاسبه قطعی','response_source_names':[],'confidence_score':1.0,'cached':False,'cache_tier':'approved','model_route':'deterministic_math','zero_token':True,'detailed':detailed,'quota':question_quota_snapshot(user['id'] if user else None)}

        # Priority 1: FAQ. This path never calls an AI provider and consumes zero tokens.
        faq = find_faq_answer(message,user,integration)
        if faq:
            answer=format_answer_for_mode(faq['answer'],detailed)
            usage=_empty_usage();duration_ms=int((time.perf_counter()-started)*1000)
            public_sources=[faq['source']];model_name='barsan-faq-zero-token'
            assistant_message_id=save_message(conversation_id,'assistant',answer,public_sources,model_name,duration_ms,'faq_hit',usage)
            record_usage(user_id=user['id'] if user else None,external_user_id=external_user_id,event_type='faq_hit',usage=usage,model=model_name,response_ms=duration_ms)
            return {'conversation_id':conversation_id,'assistant_message_id':assistant_message_id,'answer':answer,'sources':public_sources,'model':model_name,'response_ms':duration_ms,'usage':usage,'status':'faq_hit','response_section':'faq','response_section_label':RESPONSE_SECTION_META['faq']['label'],'response_source_names':response_source_names(public_sources),'confidence_score':float(faq.get('score') or 1.0),'cached':False,'cache_tier':'approved','model_route':'zero_token','zero_token':True,'detailed':detailed,'quota':question_quota_snapshot(user['id'] if user else None)}

        # Priority 2: saved answer cache. This also consumes zero tokens.
        cached = find_cached_answer(message,detailed,user,integration)
        if cached:
            duration_ms = int((time.perf_counter()-started)*1000)
            usage = _empty_usage();answer = format_answer_for_mode(cached['answer'],detailed)
            public_sources = cached['sources'];model_name = 'barsan-answer-cache-zero-token'
            assistant_message_id = save_message(conversation_id,"assistant",answer,public_sources,model_name,duration_ms,"cache_hit",usage)
            record_usage(user_id=user["id"] if user else None,external_user_id=external_user_id,event_type="cache_hit",usage=usage,model=model_name,response_ms=duration_ms)
            return {"conversation_id":conversation_id,"assistant_message_id":assistant_message_id,"answer":answer,"sources":public_sources,"model":model_name,"response_ms":duration_ms,"usage":usage,"status":"cache_hit","response_section":"cache","response_section_label":RESPONSE_SECTION_META["cache"]["label"],"response_source_names":response_source_names(public_sources),"confidence_score":max([float(x.get('score') or 0) for x in public_sources] or [1.0]),"cached":True,"cache_tier":cached.get('cache_tier','approved'),"model_route":"zero_token","zero_token":True,"detailed":detailed,'quota':question_quota_snapshot(user['id'] if user else None)}

        # Priority 3 and 4: active manager training, then uploaded resources.
        stage,sources=retrieve_priority_stage(message,user,integration=integration)
        if sources:
            model_route=select_model_route(message,stage,sources,detailed)
            answer,usage=await ask_ai(message,sources,detailed=detailed,route=model_route,memory=memory)
            answer_status='training_answer' if stage=='training' else 'answered'
            public_sources=public_source_items(sources)
            if stage=='training' and usage['total_tokens']==0:
                model_name='barsan-training-direct-zero-token'
            else:
                model_name=str(usage.get('model') or active_model_name())
        else:
            # Strict source-first mode avoids confident guesses for organizational
            # questions. Independent analysis is available only when explicitly asked.
            record_knowledge_gap(message,user['id'] if user else None)
            model_route='advanced'
            if SOURCE_FIRST_STRICT and not _question_requests_self_analysis(message):
                answer='پاسخ دقیق این پرسش در منابع، تصاویر PDF، آموزش‌ها یا سؤالات متداول موجود پیدا نشد.'
                usage=_empty_usage();answer_status='knowledge_gap'
                public_sources=[];model_name='barsan-source-first-no-match'
            else:
                answer,usage=await ask_ai_without_sources(message,detailed=detailed,route=model_route,memory=memory)
                answer_status='self_analysis' if SELF_ANALYSIS_ENABLED else 'knowledge_gap'
                public_sources=[{'source_type':'analysis','document_id':'analysis:self','file_name':'تحلیل مدل بدون منبع سازمانی','chunk_index':0,'score':0.0,'excerpt':sanitize_answer_text(answer)[:500]}]
                model_name=str(usage.get('model') or active_model_name()) if usage['total_tokens'] else 'barsan-no-source'

        duration_ms=int((time.perf_counter()-started)*1000)
        assistant_message_id=save_message(conversation_id,'assistant',answer,public_sources,model_name,duration_ms,answer_status,usage)
        record_usage(user_id=user['id'] if user else None,external_user_id=external_user_id,event_type=answer_status,usage=usage,model=model_name,response_ms=duration_ms)
        if answer_status in {'answered','training_answer'}:
            store_cached_answer(message,detailed,user,integration,answer,public_sources,model_name,cache_tier='approved',approved_by=user['id'] if user and user.get('role') in {'manager','admin'} else None)
        elif answer_status=='self_analysis':
            store_cached_answer(message,detailed,user,integration,answer,public_sources,model_name,cache_tier='temporary')
        return {'conversation_id':conversation_id,'assistant_message_id':assistant_message_id,'answer':answer,'sources':public_sources,'model':model_name,'response_ms':duration_ms,'usage':usage,'status':answer_status,'response_section':response_section_key(answer_status,model_name,public_sources),'response_section_label':response_section_details(answer_status,model_name,public_sources,usage['total_tokens'])['response_section_label'],'response_source_names':response_source_names(public_sources),'confidence_score':max([float(x.get('score') or 0) for x in public_sources] or [0.0]),'cached':False,'cache_tier':'temporary' if answer_status=='self_analysis' else 'approved','model_route':usage.get('model_route') or model_route,'api_slot':usage.get('api_slot'),'estimated_cost':usage.get('estimated_cost',0.0),'zero_token':usage['total_tokens']==0,'detailed':detailed,'quota':question_quota_snapshot(user['id'] if user else None)}
    except Exception:
        refund_question_quota(user,quota_reserved)
        raise


@app.get('/api/v1/faqs')
def list_faqs(q: str | None = None, user: dict[str,Any] = Depends(require_roles('manager','admin'))) -> list[dict[str,Any]]:
    sql="""SELECT f.*,cu.username creator_username,uu.username updater_username
    FROM faqs f LEFT JOIN users cu ON cu.id=f.created_by LEFT JOIN users uu ON uu.id=f.updated_by"""
    params=[]
    if q:
        sql += " WHERE f.question LIKE ? OR f.answer LIKE ? OR f.aliases_json LIKE ?"
        like=f"%{q.strip()}%";params=[like,like,like]
    sql += " ORDER BY f.is_active DESC,f.priority DESC,f.updated_at DESC LIMIT ?"
    params.append(FAQ_MAX_ROWS)
    with get_db() as db:rows=db.execute(sql,params).fetchall()
    result=[]
    for row in rows:
        item=dict(row)
        try:item['aliases']=json.loads(item.pop('aliases_json') or '[]')
        except json.JSONDecodeError:item['aliases']=[]
        item['allowed_roles']=_json_list(item.pop('allowed_roles_json',None))
        item['allowed_user_ids']=_json_list(item.pop('allowed_user_ids_json',None))
        item['is_active']=bool(item['is_active']);result.append(item)
    return result


@app.post('/api/v1/faqs')
def create_faq(data: FaqInput, user: dict[str,Any] = Depends(require_roles('manager','admin'))) -> dict[str,Any]:
    result=upsert_faq_rows([data.model_dump()],user['id'])
    audit(user['id'],'faq.upserted',{'question':data.question,'result':result})
    return result


@app.patch('/api/v1/faqs/{faq_id}')
def update_faq(faq_id: str, data: FaqUpdateInput, user: dict[str,Any] = Depends(require_roles('manager','admin'))) -> dict[str,bool]:
    with get_db() as db:
        row=db.execute("SELECT * FROM faqs WHERE id=?",(faq_id,)).fetchone()
        if not row:raise HTTPException(status_code=404,detail='سؤال متداول پیدا نشد.')
        current=dict(row)
        question=sanitize_answer_text(data.question) if data.question is not None else current['question']
        answer=sanitize_answer_text(data.answer) if data.answer is not None else current['answer']
        aliases=normalize_faq_aliases(data.aliases) if data.aliases is not None else json.loads(current['aliases_json'] or '[]')
        priority=100
        active=int(data.is_active) if data.is_active is not None else int(current['is_active'])
        visibility='public'
        allowed_roles=[]
        allowed_user_ids=[]
        department=None
        normalized=canonical_question_for_cache(question)
        try:
            db.execute("""UPDATE faqs SET question=?,normalized_question=?,answer=?,aliases_json=?,priority=?,is_active=?,visibility=?,allowed_roles_json=?,allowed_user_ids_json=?,department=?,updated_by=?,updated_at=? WHERE id=?""",
                (question,normalized,answer,json.dumps(aliases,ensure_ascii=False),priority,active,visibility,json.dumps(allowed_roles,ensure_ascii=False),json.dumps(allowed_user_ids),department,user['id'],now_iso(),faq_id))
        except sqlite3.IntegrityError as exc:
            raise HTTPException(status_code=409,detail='سؤال مشابه دیگری در سؤالات متداول وجود دارد.') from exc
        rebuild_faq_fts(db)
    _FAQ_RESULT_CACHE.clear()
    audit(user['id'],'faq.updated',{'faq_id':faq_id})
    return {'ok':True}


@app.delete('/api/v1/faqs/{faq_id}')
def delete_faq(faq_id: str, user: dict[str,Any] = Depends(require_roles('manager','admin'))) -> dict[str,bool]:
    with get_db() as db:
        cur=db.execute("DELETE FROM faqs WHERE id=?",(faq_id,))
        if cur.rowcount!=1:raise HTTPException(status_code=404,detail='سؤال متداول پیدا نشد.')
        rebuild_faq_fts(db)
    _FAQ_RESULT_CACHE.clear()
    audit(user['id'],'faq.deleted',{'faq_id':faq_id})
    return {'ok':True}


@app.post('/api/v1/faqs/import')
async def import_faqs(file: UploadFile = File(...), user: dict[str,Any] = Depends(require_roles('manager','admin'))) -> dict[str,Any]:
    payload=await file.read(10*1024*1024+1)
    if len(payload)>10*1024*1024:raise HTTPException(status_code=413,detail='حجم فایل سؤالات متداول باید حداکثر ۱۰ مگابایت باشد.')
    rows=parse_faq_import(file.filename or 'faqs.csv',payload)
    if not rows:raise HTTPException(status_code=400,detail='هیچ ردیف معتبر سؤال و پاسخ در فایل پیدا نشد.')
    result=upsert_faq_rows(rows,user['id'])
    audit(user['id'],'faq.imported',{'filename':file.filename,'rows':len(rows),**result})
    return {'filename':file.filename,'rows_read':len(rows),**result}


@app.get('/api/v1/faqs/template.csv')
def faq_template(user: dict[str,Any] = Depends(require_roles('manager','admin'))) -> StreamingResponse:
    out=io.StringIO();writer=csv.writer(out);writer.writerow(['question','answer','aliases','priority','active']);writer.writerow(['هزینه لغو سرویس چقدر است؟','هزینه لغو سرویس ۵۰۰ هزار تومان است.','قیمت کنسلی|مبلغ لغو',100,1])
    payload=('\ufeff'+out.getvalue()).encode('utf-8')
    return StreamingResponse(io.BytesIO(payload),media_type='text/csv; charset=utf-8',headers={'Content-Disposition':'attachment; filename=barsan_faq_template.csv'})



def _transcription_model_for_slot(slot: int) -> str:
    return {
        1:AI_TRANSCRIPTION_MODEL_1,
        2:AI_TRANSCRIPTION_MODEL_2,
        3:AI_TRANSCRIPTION_MODEL_3,
        4:AI_TRANSCRIPTION_MODEL_4,
    }.get(slot,'')


def _clean_transcript_text(value: str) -> str:
    text=sanitize_answer_text(value)
    words=text.split()
    compact=[]
    for word in words:
        token=re.sub(r'[،,.؟!؛:]','',word)
        previous=re.sub(r'[،,.؟!؛:]','',compact[-1]) if compact else ''
        if token and token==previous: continue
        compact.append(word)
    for size in range(6,1,-1):
        changed=True
        while changed:
            changed=False
            for index in range(size,len(compact)-size+1):
                if compact[index-size:index]==compact[index:index+size]:
                    del compact[index:index+size];changed=True;break
    return ' '.join(compact).strip()


async def transcribe_audio_bytes(filename: str, content_type: str, payload: bytes) -> tuple[str, dict[str, Any]]:
    errors=[]
    timeout=httpx.Timeout(AI_TIMEOUT_SECONDS,connect=min(20.0,AI_TIMEOUT_SECONDS),read=AI_TIMEOUT_SECONDS,write=AI_TIMEOUT_SECONDS,pool=20.0)
    client=_HTTP_CLIENT
    owns_client=False
    if client is None:
        client=httpx.AsyncClient(timeout=timeout,follow_redirects=True);owns_client=True
    try:
        for slot in configured_ai_slots():
            model=_transcription_model_for_slot(int(slot['slot']))
            if not model: continue
            headers={AI_AUTH_HEADER:f"{AI_AUTH_SCHEME} {slot['api_key']}".strip()}
            try:
                response=await client.post(
                    f"{slot['base_url']}/audio/transcriptions",
                    headers=headers,
                    data={'model':model,'language':'fa','response_format':'json','temperature':'0',
                          'prompt':'متن فارسی سازمانی را دقیق، بدون تکرار کلمات، با حفظ اعداد، نام‌ها و علائم نگارشی بنویس.'},
                    files={'file':(Path(filename or 'voice.webm').name,payload,content_type or 'application/octet-stream')},
                    timeout=timeout,
                )
                if response.status_code>=400:
                    errors.append(f"API {slot['slot']}: HTTP {response.status_code} {response.text[:180]}")
                    continue
                data=response.json()
                text=_clean_transcript_text(data.get('text') or data.get('transcript') or '')
                if text:
                    return text,{'api_slot':slot['slot'],'provider_label':slot['label'],'model':model}
                errors.append(f"API {slot['slot']}: متن خالی")
            except Exception as exc:
                errors.append(f"API {slot['slot']}: {sanitize_answer_text(str(exc))[:180]}")
    finally:
        if owns_client: await client.aclose()
    raise HTTPException(status_code=503,detail='تبدیل ویس به متن انجام نشد. مدل تبدیل گفتار در Variables تنظیم یا در دسترس نیست. '+(' | '.join(errors[-3:])))


@app.post('/api/v1/speech/transcribe')
async def transcribe_voice(file: UploadFile=File(...),user:dict[str,Any]=Depends(require_roles('manager','admin'))) -> dict[str,Any]:
    payload=await file.read(TRANSCRIPTION_MAX_MB*1024*1024+1)
    if len(payload)>TRANSCRIPTION_MAX_MB*1024*1024:
        raise HTTPException(status_code=413,detail=f'حجم فایل صوتی باید حداکثر {TRANSCRIPTION_MAX_MB} مگابایت باشد.')
    if not payload:
        raise HTTPException(status_code=400,detail='فایل صوتی خالی است.')
    text,meta=await transcribe_audio_bytes(file.filename or 'voice.webm',file.content_type or 'audio/webm',payload)
    audit(user['id'],'speech.transcribed',{'filename':file.filename,'size_bytes':len(payload),'api_slot':meta.get('api_slot'),'model':meta.get('model')})
    return {'text':text,**meta}


class TrainingChatInput(BaseModel):
    # Long operational procedures and multi-part calculation rules need more
    # room than ordinary chat messages. Keep chat at 6K, but allow training
    # entries up to 15K characters (2.5x the previous limit).
    message: str = Field(min_length=3, max_length=15000)
    effective_from: str | None = None
    expires_at: str | None = None
    priority: int = Field(default=100, ge=1, le=999)
    visibility: str = 'public'
    allowed_roles: list[str] = Field(default_factory=list)
    allowed_user_ids: list[int] = Field(default_factory=list)
    department: str | None = Field(default=None, max_length=100)


class TrainingReviewInput(BaseModel):
    status: str


class KnowledgeGapStatusInput(BaseModel):
    status: str


class SystemControlInput(BaseModel):
    chat_enabled: bool
    maintenance_message: str | None = Field(default=None, max_length=500)


def _persian_number_to_int(value: str) -> int | None:
    mapping = {"یک": 1, "دو": 2, "سه": 3, "چهار": 4, "پنج": 5, "شش": 6, "هفت": 7}
    if value in mapping:
        return mapping[value]
    trans = str.maketrans("۰۱۲۳۴۵۶۷۸۹", "0123456789")
    value = value.translate(trans)
    return int(value) if value.isdigit() else None


def _normalize_user_datetime(value: str | None) -> str | None:
    if not value: return None
    try:
        dt=datetime.fromisoformat(value.replace('Z','+00:00'))
    except ValueError as exc:
        raise HTTPException(status_code=400,detail='قالب تاریخ و زمان معتبر نیست.') from exc
    if dt.tzinfo is None:
        dt=dt.replace(tzinfo=timezone(timedelta(minutes=LOCAL_TIMEZONE_OFFSET_MINUTES)))
    return dt.astimezone(timezone.utc).isoformat()


def _infer_effective_date(message: str, supplied: str | None) -> str:
    normalized=_normalize_user_datetime(supplied)
    if normalized: return normalized
    match=re.search(r'(یک|دو|سه|چهار|پنج|شش|هفت|[۰-۹0-9]+)\s*روز\s*(?:دیگر|دیگه|بعد)',message)
    if match:
        days=_persian_number_to_int(match.group(1)) or 0
        return (datetime.now(timezone.utc)+timedelta(days=days)).isoformat()
    return now_iso()


async def interpret_training(message: str, effective_from: str | None) -> tuple[dict[str, Any], dict[str, int]]:
    if TRAINING_LOCAL_PARSER_ONLY:
        parsed=parse_training_locally(message,effective_from,_infer_effective_date)
        usage=_empty_usage()
        usage.update({'model_route':'local_training_parser','provider_label':'Barsan','model':'barsan-training-parser-zero-token'})
        return parsed,usage
    topic_match = re.search(r"(مبلغ\s+کنسلی\s+[\wآ-ی]+)", message)
    fallback_topic = (
        topic_match.group(1)
        if topic_match
        else re.split(r"\s+(?:از|به|تغییر|جایگزین|است|می‌شود)\s+", message, maxsplit=1)[0]
    ).strip()
    fallback = {
        "topic": (fallback_topic or message[:100].strip())[:160],
        "answer": message.strip(),
        "effective_from": _infer_effective_date(message, effective_from),
    }
    if AI_PROVIDER == "local":
        usage = {
            "prompt_tokens": estimate_tokens(message),
            "output_tokens": estimate_tokens(fallback["answer"]),
            "total_tokens": estimate_tokens(message) + estimate_tokens(fallback["answer"]),
        }
        return fallback, usage

    prompt = f"""
پیام زیر یک آموزش سازمانی برای دستیار بارسان است.
آن را بدون تغییر معنا به یک شیء JSON معتبر تبدیل کن و فقط JSON بده:
{{"topic":"موضوع کوتاه","answer":"پاسخ قطعی و کامل برای کارشناس"}}
تاریخ‌ها، اعداد، نام‌ها و استثناها باید دقیقاً حفظ شوند. هیچ داده‌ای اضافه نکن.
پیام: {message}
""".strip()
    try:
        text, usage, _ = await _generate_ai_text(
            [
                {"role": "system", "content": "فقط JSON معتبر و بدون Markdown تولید کن."},
                {"role": "user", "content": prompt},
            ],
            max_tokens=700,
            temperature=0.0,
        )
        json_match = re.search(r"\{.*\}", text, flags=re.S)
        parsed = json.loads(json_match.group(0)) if json_match else {}
        fallback["topic"] = str(parsed.get("topic") or fallback["topic"])[:160]
        fallback["answer"] = str(parsed.get("answer") or fallback["answer"]).strip()
        return fallback, usage
    except Exception:
        usage = {
            "prompt_tokens": estimate_tokens(prompt),
            "output_tokens": estimate_tokens(fallback["answer"]),
            "total_tokens": estimate_tokens(prompt) + estimate_tokens(fallback["answer"]),
        }
        return fallback, usage


def upsert_math_template(
    db: sqlite3.Connection,training_id: str,template: dict[str, Any],actor_id: int,
) -> str:
    template_id=str(uuid.uuid4());name_key=normalize_text(str(template['name']))[:240];ts=now_iso()
    db.execute("UPDATE math_templates SET is_active=0,updated_at=? WHERE name_key=?",(ts,name_key))
    db.execute(
        """INSERT INTO math_templates(
               id,training_id,name,name_key,variables_json,expression,display_expression,unit,
               is_active,created_by,created_at,updated_at
           ) VALUES(?,?,?,?,?,?,?,?,1,?,?,?)""",
        (template_id,training_id,str(template['name']),name_key,json.dumps(template['variables'],ensure_ascii=False),
         str(template['expression']),str(template['display_expression']),str(template.get('unit') or ''),actor_id,ts,ts),
    )
    return template_id


def activate_training(db: sqlite3.Connection,training_id: str,approver_id: int) -> None:
    row=db.execute("SELECT id,topic,instruction,canonical_key FROM training_rules WHERE id=?",(training_id,)).fetchone()
    if not row: raise HTTPException(status_code=404,detail='آموزش پیدا نشد.')
    new_key=row['canonical_key'] or canonical_training_key(row['topic'],row['instruction'])
    active=db.execute("SELECT id,canonical_key,topic,instruction FROM training_rules WHERE status='active' AND id!=?",(training_id,)).fetchall()
    superseded=[]
    for old in active:
        old_key=old['canonical_key'] or canonical_training_key(old['topic'],old['instruction'])
        if old_key==new_key or _key_similarity(old_key,new_key)>=0.60:
            superseded.append(old['id'])
    for old_id in superseded:
        db.execute("UPDATE training_rules SET status='superseded',updated_at=? WHERE id=?",(now_iso(),old_id))
        db.execute("UPDATE math_templates SET is_active=0,updated_at=? WHERE training_id=?",(now_iso(),old_id))
    db.execute("UPDATE training_rules SET status='active',approved_by=?,canonical_key=?,supersedes_id=?,updated_at=? WHERE id=?",(approver_id,new_key,superseded[0] if superseded else None,now_iso(),training_id))
    rebuild_training_fts(db)


@app.post('/api/v1/training/chat')
async def training_chat(data:TrainingChatInput,user:dict[str,Any]=Depends(require_roles('manager','admin'))) -> dict[str,Any]:
    started=time.perf_counter();parsed,usage=await interpret_training(data.message,data.effective_from)
    math_template=parse_math_template_definition(data.message)
    training_id=str(uuid.uuid4())
    status='active'
    topic_key=normalize_text(parsed['topic'])[:240] or normalize_text(data.message)[:240]
    canonical_key=canonical_training_key(parsed['topic'],data.message)
    effective_from=now_iso();expires_at=None
    with get_db() as db:
        visibility='public'
        allowed_roles=[]
        allowed_user_ids=[]
        department=None
        db.execute("""INSERT INTO training_rules(id,topic,topic_key,canonical_key,instruction,answer,priority,status,effective_from,expires_at,visibility,allowed_roles_json,allowed_user_ids_json,department,created_by,approved_by,created_at,updated_at)
        VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
        (training_id,parsed['topic'],topic_key,canonical_key,data.message.strip(),parsed['answer'],100,status,effective_from,expires_at,visibility,json.dumps(allowed_roles,ensure_ascii=False),json.dumps(allowed_user_ids),department,user['id'],user['id'],now_iso(),now_iso()))
        activate_training(db,training_id,user['id'])
        math_template_id=upsert_math_template(db,training_id,math_template,user['id']) if math_template else None
    duration_ms=int((time.perf_counter()-started)*1000)
    record_usage(user_id=user['id'],external_user_id=None,event_type='training',usage=usage,model=str(usage.get('model') or active_model_name()),response_ms=duration_ms)
    audit(user['id'],'training.created',{'training_id':training_id,'status':status,'topic':parsed['topic']})
    if status=='pending':notify_admin('training_pending','آموزش جدید مدیر نیازمند تأیید است',{'training_id':training_id,'manager':user['username'],'topic':parsed['topic']},'warning')
    else:notify_admin('training_active','آموزش اولویت‌دار فعال شد',{'training_id':training_id,'topic':parsed['topic']},'success')
    assistant_message='آموزش ثبت و فعال شد و از این پس برای همه کاربران قابل استفاده است.'
    if math_template:
        assistant_message+=f" فرمول «{math_template['name']}» نیز فعال شد و با اعداد جدید بدون مصرف توکن محاسبه می‌شود."
    return {'training_id':training_id,'topic':parsed['topic'],'answer':parsed['answer'],'effective_from':effective_from,'expires_at':expires_at,'status':status,'assistant_message':assistant_message,'math_template_id':math_template_id,'math_template':math_template,'usage':usage}


@app.get("/api/v1/training/rules")
def training_rules(
    status: str | None = None,
    user: dict[str, Any] = Depends(require_roles("manager", "admin")),
) -> list[dict[str, Any]]:
    sql = """
    SELECT tr.*, cu.username AS creator_username, au.username AS approver_username
    FROM training_rules tr
    LEFT JOIN users cu ON cu.id = tr.created_by
    LEFT JOIN users au ON au.id = tr.approved_by
    """
    params: list[Any] = []
    if status:
        sql += " WHERE tr.status = ?"
        params.append(status)
    sql += " ORDER BY tr.updated_at DESC LIMIT 500"
    with get_db() as db:
        rows = db.execute(sql, params).fetchall()
    return [dict(r) for r in rows]


@app.patch('/api/v1/admin/training/{training_id}')
def review_training(training_id:str,data:TrainingReviewInput,owner:dict[str,Any]=Depends(require_owner)) -> dict[str,Any]:
    if data.status not in {'active','rejected'}:raise HTTPException(status_code=400,detail='وضعیت فقط active یا rejected است.')
    with get_db() as db:
        row=db.execute("SELECT id,topic FROM training_rules WHERE id=?",(training_id,)).fetchone()
        if not row:raise HTTPException(status_code=404,detail='آموزش پیدا نشد.')
        if data.status=='active':activate_training(db,training_id,owner['id'])
        else:
            db.execute("UPDATE training_rules SET status='rejected',approved_by=?,updated_at=? WHERE id=?",(owner['id'],now_iso(),training_id))
            db.execute("UPDATE math_templates SET is_active=0,updated_at=? WHERE training_id=?",(now_iso(),training_id));rebuild_training_fts(db)
    audit(owner['id'],'training.reviewed',{'training_id':training_id,'status':data.status});notify_admin('training_review','وضعیت آموزش تغییر کرد',{'training_id':training_id,'status':data.status})
    return {'ok':True,'status':data.status}


@app.get('/api/v1/manager/analytics/users')
def user_analytics(user:dict[str,Any]=Depends(require_roles('manager','admin'))) -> list[dict[str,Any]]:
    with get_db() as db:
        registered=[dict(r) for r in db.execute("""WITH qs AS(SELECT c.user_id,COUNT(m.id) question_count,MAX(m.created_at) last_question FROM conversations c JOIN messages m ON m.conversation_id=c.id AND m.role='user' WHERE c.user_id IS NOT NULL GROUP BY c.user_id),us AS(SELECT user_id,SUM(prompt_tokens) prompt_tokens,SUM(output_tokens) output_tokens,SUM(total_tokens) total_tokens,CAST(COALESCE(AVG(response_ms),0) AS INTEGER) avg_response_ms,MAX(created_at) last_usage FROM usage_events WHERE user_id IS NOT NULL GROUP BY user_id) SELECT u.id,u.username,u.email,u.name,u.role,u.is_active,u.is_owner,'registered' entity_type,COALESCE(qs.question_count,0) question_count,COALESCE(us.prompt_tokens,0) prompt_tokens,COALESCE(us.output_tokens,0) output_tokens,COALESCE(us.total_tokens,0) total_tokens,COALESCE(us.avg_response_ms,0) avg_response_ms,MAX(COALESCE(us.last_usage,''),COALESCE(qs.last_question,''),u.created_at) last_activity FROM users u LEFT JOIN qs ON qs.user_id=u.id LEFT JOIN us ON us.user_id=u.id ORDER BY total_tokens DESC,question_count DESC""").fetchall()]
        external=[dict(r) for r in db.execute("""WITH qs AS(SELECT c.external_user_id,COUNT(m.id) question_count,MAX(m.created_at) last_question FROM conversations c JOIN messages m ON m.conversation_id=c.id AND m.role='user' WHERE c.user_id IS NULL AND c.external_user_id IS NOT NULL GROUP BY c.external_user_id),us AS(SELECT external_user_id,SUM(prompt_tokens) prompt_tokens,SUM(output_tokens) output_tokens,SUM(total_tokens) total_tokens,CAST(COALESCE(AVG(response_ms),0) AS INTEGER) avg_response_ms,MAX(created_at) last_usage FROM usage_events WHERE user_id IS NULL AND external_user_id IS NOT NULL GROUP BY external_user_id) SELECT NULL id,COALESCE(qs.external_user_id,us.external_user_id) username,NULL email,COALESCE(qs.external_user_id,us.external_user_id) name,'external' role,1 is_active,0 is_owner,'external' entity_type,COALESCE(qs.question_count,0) question_count,COALESCE(us.prompt_tokens,0) prompt_tokens,COALESCE(us.output_tokens,0) output_tokens,COALESCE(us.total_tokens,0) total_tokens,COALESCE(us.avg_response_ms,0) avg_response_ms,MAX(COALESCE(us.last_usage,''),COALESCE(qs.last_question,'')) last_activity FROM qs LEFT JOIN us ON us.external_user_id=qs.external_user_id UNION SELECT NULL,us.external_user_id,NULL,us.external_user_id,'external',1,0,'external',0,us.prompt_tokens,us.output_tokens,us.total_tokens,us.avg_response_ms,us.last_usage FROM us LEFT JOIN qs ON qs.external_user_id=us.external_user_id WHERE qs.external_user_id IS NULL""").fetchall()]
    return sorted(registered+external,key=lambda r:(r.get('total_tokens') or 0,r.get('question_count') or 0),reverse=True)


def _question_rows(search:str|None=None,user_id:int|None=None,external_user_id:str|None=None,limit:int=2000,offset:int=0) -> list[dict[str,Any]]:
    sql="""
    WITH timeline AS (
      SELECT m.*,
        LEAD(role) OVER(PARTITION BY conversation_id ORDER BY created_at,id) next_role,
        LEAD(content) OVER(PARTITION BY conversation_id ORDER BY created_at,id) next_content,
        LEAD(status) OVER(PARTITION BY conversation_id ORDER BY created_at,id) next_status,
        LEAD(prompt_tokens) OVER(PARTITION BY conversation_id ORDER BY created_at,id) next_prompt_tokens,
        LEAD(output_tokens) OVER(PARTITION BY conversation_id ORDER BY created_at,id) next_output_tokens,
        LEAD(total_tokens) OVER(PARTITION BY conversation_id ORDER BY created_at,id) next_total_tokens,
        LEAD(response_ms) OVER(PARTITION BY conversation_id ORDER BY created_at,id) next_response_ms,
        LEAD(model) OVER(PARTITION BY conversation_id ORDER BY created_at,id) next_model,
        LEAD(sources_json) OVER(PARTITION BY conversation_id ORDER BY created_at,id) next_sources_json,
        LEAD(api_slot) OVER(PARTITION BY conversation_id ORDER BY created_at,id) next_api_slot,
        LEAD(model_route) OVER(PARTITION BY conversation_id ORDER BY created_at,id) next_model_route,
        LEAD(estimated_cost) OVER(PARTITION BY conversation_id ORDER BY created_at,id) next_estimated_cost,
        LEAD(confidence_score) OVER(PARTITION BY conversation_id ORDER BY created_at,id) next_confidence_score
      FROM messages m
    )
    SELECT q.id question_id,q.content question,q.created_at asked_at,c.id conversation_id,c.user_id,c.external_user_id,
      COALESCE(u.username,u.email,c.external_user_id,'-') requester,u.name requester_name,
      CASE WHEN q.next_role='assistant' THEN q.next_content END answer,
      CASE WHEN q.next_role='assistant' THEN COALESCE(q.next_status,'answered') ELSE 'unanswered' END status,
      CASE WHEN q.next_role='assistant' THEN COALESCE(q.next_prompt_tokens,0) ELSE 0 END prompt_tokens,
      CASE WHEN q.next_role='assistant' THEN COALESCE(q.next_output_tokens,0) ELSE 0 END output_tokens,
      CASE WHEN q.next_role='assistant' THEN COALESCE(q.next_total_tokens,0) ELSE 0 END total_tokens,
      CASE WHEN q.next_role='assistant' THEN COALESCE(q.next_response_ms,0) ELSE 0 END response_ms,
      CASE WHEN q.next_role='assistant' THEN q.next_model END model,
      CASE WHEN q.next_role='assistant' THEN COALESCE(q.next_sources_json,'[]') ELSE '[]' END sources_json,
      CASE WHEN q.next_role='assistant' THEN q.next_api_slot END api_slot,
      CASE WHEN q.next_role='assistant' THEN q.next_model_route END model_route,
      CASE WHEN q.next_role='assistant' THEN COALESCE(q.next_estimated_cost,0) ELSE 0 END estimated_cost,
      CASE WHEN q.next_role='assistant' THEN q.next_confidence_score END confidence_score
    FROM timeline q JOIN conversations c ON c.id=q.conversation_id LEFT JOIN users u ON u.id=c.user_id
    WHERE q.role='user'
    """
    params=[]
    if search:
        sql+=" AND (q.content LIKE ? OR COALESCE(u.username,u.email,u.name,c.external_user_id,'') LIKE ?)";like=f'%{search}%';params.extend([like,like])
    if user_id is not None:sql+=' AND c.user_id=?';params.append(user_id)
    if external_user_id is not None:sql+=' AND c.external_user_id=?';params.append(external_user_id)
    sql+=' ORDER BY q.created_at DESC LIMIT ? OFFSET ?';params.extend([limit,offset])
    with get_db() as db:rows=db.execute(sql,params).fetchall()
    result=[]
    for row in rows:
        item=dict(row)
        item.update(response_section_details(item.get('status'),item.get('model'),item.get('sources_json'),item.get('total_tokens') or 0))
        result.append(item)
    return result


def _question_count(search:str|None=None,user_id:int|None=None,external_user_id:str|None=None) -> int:
    sql="SELECT COUNT(*) FROM messages q JOIN conversations c ON c.id=q.conversation_id LEFT JOIN users u ON u.id=c.user_id WHERE q.role='user'";params=[]
    if search:sql+=" AND (q.content LIKE ? OR COALESCE(u.username,u.email,u.name,c.external_user_id,'') LIKE ?)";like=f'%{search}%';params.extend([like,like])
    if user_id is not None:sql+=' AND c.user_id=?';params.append(user_id)
    if external_user_id is not None:sql+=' AND c.external_user_id=?';params.append(external_user_id)
    with get_db() as db:return int(db.execute(sql,params).fetchone()[0])


@app.get('/api/v1/manager/analytics/questions')
def question_analytics(q:str|None=None,user_id:int|None=None,external_user_id:str|None=None,page:int=1,page_size:int=100,user:dict[str,Any]=Depends(require_roles('manager','admin'))) -> dict[str,Any]:
    page=max(1,page);page_size=max(10,min(page_size,500));total=_question_count(q,user_id,external_user_id)
    return {'items':_question_rows(q,user_id,external_user_id,page_size,(page-1)*page_size),'total':total,'page':page,'page_size':page_size,'pages':max(1,(total+page_size-1)//page_size)}


@app.get("/api/v1/manager/knowledge-gaps")
def knowledge_gaps(
    status: str | None = None,
    user: dict[str, Any] = Depends(require_roles("manager", "admin")),
) -> list[dict[str, Any]]:
    sql = "SELECT * FROM knowledge_gaps"
    params: list[Any] = []
    if status:
        sql += " WHERE status = ?"
        params.append(status)
    sql += " ORDER BY occurrence_count DESC, last_seen DESC LIMIT 500"
    with get_db() as db:
        rows = db.execute(sql, params).fetchall()
    return [dict(r) for r in rows]


@app.patch("/api/v1/manager/knowledge-gaps/{gap_id}")
def update_gap_status(
    gap_id: int,
    data: KnowledgeGapStatusInput,
    user: dict[str, Any] = Depends(require_roles("manager", "admin")),
) -> dict[str, Any]:
    if data.status not in {"open", "in_training", "resolved", "ignored"}:
        raise HTTPException(status_code=400, detail="وضعیت شکاف دانشی نامعتبر است.")
    with get_db() as db:
        cursor = db.execute("UPDATE knowledge_gaps SET status = ? WHERE id = ?", (data.status, gap_id))
        if cursor.rowcount == 0:
            raise HTTPException(status_code=404, detail="مورد پیدا نشد.")
    audit(user["id"], "knowledge_gap.updated", {"gap_id": gap_id, "status": data.status})
    return {"ok": True}



@app.get('/api/v1/admin/api-pool')
def get_api_pool(admin: dict[str,Any] = Depends(require_roles('admin'))) -> dict[str,Any]:
    return api_pool_public_status()


@app.post('/api/v1/admin/api-pool/reset')
def reset_api_pool(admin: dict[str,Any] = Depends(require_roles('admin'))) -> dict[str,Any]:
    with get_db() as db:
        db.execute("UPDATE ai_api_slot_state SET blocked_until=NULL,last_status='ready',last_error=NULL,updated_at=?",(now_iso(),))
        db.execute("""INSERT INTO system_settings(key,value,updated_by,updated_at) VALUES('active_api_slot','1',?,?)
        ON CONFLICT(key) DO UPDATE SET value='1',updated_by=excluded.updated_by,updated_at=excluded.updated_at""",(admin['id'],now_iso()))
    audit(admin['id'],'api_pool.reset',{})
    return api_pool_public_status()

@app.get('/api/v1/admin/analytics/provider-usage')
def admin_provider_usage(days: int=30, admin: dict[str,Any]=Depends(require_roles('admin'))) -> dict[str,Any]:
    return provider_usage_dashboard(days)


@app.get('/api/v1/manager/analytics/quality')
def manager_quality(days: int=30, user: dict[str,Any]=Depends(require_roles('manager','admin'))) -> dict[str,Any]:
    return feedback_quality_dashboard(days)


@app.get('/api/v1/admin/health')
def admin_health(run_now: bool=False, admin: dict[str,Any]=Depends(require_roles('admin'))) -> dict[str,Any]:
    if run_now:
        return run_health_check(notify=True)
    with get_db() as db:
        row=db.execute("SELECT details FROM health_checks WHERE component='system' ORDER BY checked_at DESC LIMIT 1").fetchone()
    return json.loads(row['details']) if row else run_health_check(notify=False)


@app.get('/api/v1/admin/backups')
def backup_history(admin: dict[str,Any]=Depends(require_owner)) -> list[dict[str,Any]]:
    with get_db() as db:
        rows=db.execute("SELECT id,action,filename,size_bytes,status,details,created_at FROM backup_history ORDER BY created_at DESC LIMIT 100").fetchall()
    result=[]
    for row in rows:
        item=dict(row)
        try: details=json.loads(item.get('details') or '{}')
        except json.JSONDecodeError: details={}
        stored=Path(details.get('stored_path') or '')
        item['automatic']=bool(details.get('automatic') or item.get('action')=='auto_backup')
        item['stored_available']=bool(stored and stored.parent==BACKUP_DIR and stored.is_file())
        item['details']=details
        result.append(item)
    return result


@app.get('/api/v1/admin/backups/saved/{backup_id}')
def download_saved_backup(backup_id: str, owner: dict[str,Any]=Depends(require_owner)) -> StreamingResponse:
    with get_db() as db:
        row=db.execute("SELECT filename,details FROM backup_history WHERE id=? AND status='success'",(backup_id,)).fetchone()
    if not row:
        raise HTTPException(status_code=404,detail='فایل پشتیبان پیدا نشد.')
    try: details=json.loads(row['details'] or '{}')
    except json.JSONDecodeError: details={}
    path=Path(details.get('stored_path') or '')
    if not path or path.parent!=BACKUP_DIR or not path.is_file():
        raise HTTPException(status_code=404,detail='نسخه ذخیره‌شده این پشتیبان موجود نیست.')
    return StreamingResponse(path.open('rb'),media_type='application/zip',headers={'Content-Disposition':f'attachment; filename="{Path(row["filename"]).name}"'})


@app.get('/api/v1/admin/backups/download')
def download_backup(owner: dict[str,Any]=Depends(require_owner)) -> StreamingResponse:
    payload,filename,backup_id=create_backup_bytes(owner['id'])
    audit(owner['id'],'backup.created',{'backup_id':backup_id,'filename':filename,'size_bytes':len(payload)})
    headers={'Content-Disposition':f'attachment; filename="{filename}"','X-Barsan-Backup-Id':backup_id}
    return StreamingResponse(io.BytesIO(payload),media_type='application/zip',headers=headers)


@app.post('/api/v1/admin/backups/restore')
async def restore_backup(file: UploadFile=File(...), owner: dict[str,Any]=Depends(require_owner)) -> dict[str,Any]:
    payload=await file.read(BACKUP_MAX_MB*1024*1024+1)
    result=restore_backup_bytes(payload,owner['id'])
    audit(result.get('actor_id'),'backup.restored',{'filename':Path(file.filename or 'backup.zip').name,**result})
    notify_admin('backup_restored','بازیابی فایل پشتیبان انجام شد',{'actor':owner['username'],'source_release':result.get('source_release')},'warning')
    return result


@app.get('/api/v1/admin/system-control')
def get_system_control(owner:dict[str,Any]=Depends(require_owner)) -> dict[str,Any]:
    with get_db() as db:
        unread=db.execute("SELECT COUNT(*) FROM admin_notifications n LEFT JOIN admin_notification_reads r ON r.notification_id=n.id AND r.user_id=? WHERE r.notification_id IS NULL",(owner['id'],)).fetchone()[0]
        last=db.execute("SELECT MAX(updated_at) FROM system_settings").fetchone()[0]
    return {'chat_enabled':system_setting_bool('chat_enabled',True),'maintenance_message':system_setting('maintenance_message'),'unread_notifications':unread,'last_update':last,'note':'این کلید سرویس پاسخ‌گویی را کنترل می‌کند؛ پنل مدیریت روشن می‌ماند.'}


@app.patch('/api/v1/admin/system-control')
def set_system_control(data:SystemControlInput,owner:dict[str,Any]=Depends(require_owner)) -> dict[str,Any]:
    update_system_setting('chat_enabled','true' if data.chat_enabled else 'false',owner['id'])
    if data.maintenance_message is not None:update_system_setting('maintenance_message',data.maintenance_message.strip(),owner['id'])
    audit(owner['id'],'system.chat_toggled',{'chat_enabled':data.chat_enabled});notify_admin('system_control','وضعیت سرویس پاسخ‌گویی تغییر کرد',{'chat_enabled':data.chat_enabled,'admin':owner['username']},'warning' if not data.chat_enabled else 'success')
    return get_system_control(owner)


@app.get('/api/v1/admin/notifications')
def admin_notifications(owner:dict[str,Any]=Depends(require_owner)) -> list[dict[str,Any]]:
    with get_db() as db:
        rows=db.execute("SELECT n.*,CASE WHEN r.notification_id IS NULL THEN 0 ELSE 1 END is_read_by_me FROM admin_notifications n LEFT JOIN admin_notification_reads r ON r.notification_id=n.id AND r.user_id=? ORDER BY n.created_at DESC LIMIT 300",(owner['id'],)).fetchall()
    return [dict(r) for r in rows]


@app.post('/api/v1/admin/notifications/read-all')
def read_all_notifications(owner:dict[str,Any]=Depends(require_owner)) -> dict[str,bool]:
    with get_db() as db:
        db.execute("INSERT OR IGNORE INTO admin_notification_reads(notification_id,user_id,read_at) SELECT id,?,? FROM admin_notifications",(owner['id'],now_iso()))
    return {'ok':True}








def _excel_style_sheet(ws) -> None:
    dark='0B1A30';gold='B6913A';white='FFFFFF';thin=Side(style='thin',color='E5E7EB')
    for cell in ws[1]:
        cell.fill=PatternFill('solid',fgColor=dark);cell.font=Font(color=white,bold=True);cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True);cell.border=Border(bottom=thin)
    ws.freeze_panes='A2';ws.auto_filter.ref=ws.dimensions
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment=Alignment(vertical='top',wrap_text=True);cell.border=Border(bottom=thin)
    for col in ws.columns:
        letter=col[0].column_letter
        max_len=max((len(str(c.value)) if c.value is not None else 0) for c in col[:250])
        ws.column_dimensions[letter].width=min(max(max_len+2,11),48)


def build_excel_report(include_audit: bool=False) -> bytes:
    users=user_analytics({'role':'admin'})
    total_questions=_question_count()
    questions=_question_rows(None,None,None,EXPORT_ROW_LIMIT,0)
    gaps=knowledge_gaps(None,{'role':'admin'})
    trainings=training_rules(None,{'role':'admin'})
    wb=Workbook();summary=wb.active;summary.title='Summary'
    summary.append(['گزارش سازمانی بارسان','مقدار'])
    summary.append(['زمان تولید',now_iso()])
    summary.append(['تعداد کاربران و کانال‌های خارجی',0])
    summary.append(['کل سؤال‌های دیتابیس',total_questions])
    summary.append(['سؤال‌های صادرشده',0])
    summary.append(['کل توکن ورودی',0])
    summary.append(['کل توکن خروجی',0])
    summary.append(['کل مصرف توکن',0])
    summary.append(['میانگین زمان پاسخ (ms)',0])
    summary.append(['شکاف‌های دانشی باز',0])
    summary.append(['آموزش‌های فعال',0])
    summary.append(['وضعیت محدودیت خروجی','کامل' if total_questions<=EXPORT_ROW_LIMIT else f'محدود به {EXPORT_ROW_LIMIT} ردیف'])

    ws=wb.create_sheet('Users')
    ws.append(['شناسه','شناسه نمایشی','نام','ایمیل','نوع/نقش','تعداد سؤال','توکن ورودی','توکن خروجی','کل توکن','میانگین پاسخ ms','آخرین فعالیت','وضعیت'])
    for r in users:
        ws.append([r.get('id'),r.get('username'),r.get('name'),r.get('email'),r.get('role'),r.get('question_count',0),r.get('prompt_tokens',0),r.get('output_tokens',0),r.get('total_tokens',0),r.get('avg_response_ms',0),r.get('last_activity'),'فعال' if r.get('is_active') else 'غیرفعال'])
    user_end=max(2,ws.max_row);total_row=ws.max_row+1
    ws.append(['جمع','','','','',f'=SUM(F2:F{user_end})',f'=SUM(G2:G{user_end})',f'=SUM(H2:H{user_end})',f'=SUM(I2:I{user_end})',f'=IFERROR(AVERAGEIF(J2:J{user_end},">0"),0)','',''])
    for c in ws[total_row]:c.font=Font(bold=True,color='FFFFFF');c.fill=PatternFill('solid',fgColor='B6913A')

    qws=wb.create_sheet('Questions')
    qws.append(['شناسه سؤال','کاربر','نام کاربر','سؤال','پاسخ','بخش پاسخ‌دهی','منابع استفاده‌شده','بدون مصرف توکن','وضعیت','توکن ورودی','توکن خروجی','کل توکن','زمان پاسخ ms','زمان سؤال','شناسه گفتگو'])
    for r in questions:qws.append([r['question_id'],r['requester'],r.get('requester_name'),r['question'],r.get('answer'),r.get('response_section_label'), ' | '.join(r.get('response_source_names') or []), 'بله' if r.get('zero_token') else 'خیر',r['status'],r['prompt_tokens'],r['output_tokens'],r['total_tokens'],r['response_ms'],r['asked_at'],r['conversation_id']])
    q_end=max(2,qws.max_row)

    source_summary=response_source_stats(3650)
    sws=wb.create_sheet('Answer_Sources')
    sws.append(['بخش پاسخ‌دهی','تعداد پاسخ','درصد کارکرد','پاسخ بدون توکن','درصد بدون توکن در بخش','کل توکن','میانگین زمان پاسخ ms','توضیح'])
    for item in source_summary['items']:
        sws.append([item['label'],item['value'],item['percentage']/100,item['zero_token_count'],item['zero_token_percentage']/100,item['total_tokens'],item['avg_response_ms'],item['description']])
    for row in range(2,sws.max_row+1):
        sws.cell(row=row,column=3).number_format='0.0%'
        sws.cell(row=row,column=5).number_format='0.0%'

    gws=wb.create_sheet('Knowledge_Gaps');gws.append(['شناسه','نمونه سؤال','تعداد تکرار','اولین مشاهده','وضعیت','آخرین مشاهده','آموزش مرتبط'])
    for r in gaps:gws.append([r['id'],r['sample_question'],r['occurrence_count'],r['first_seen'],r['status'],r['last_seen'],r['assigned_training_id']])
    tws=wb.create_sheet('Training');tws.append(['شناسه','موضوع','آموزش','پاسخ قطعی','اولویت','وضعیت','زمان اجرا UTC','انقضا UTC','سازنده','تأییدکننده','آخرین تغییر','جایگزین آموزش'])
    for r in trainings:tws.append([r['id'],r['topic'],r['instruction'],r['answer'],r['priority'],r['status'],r['effective_from'],r['expires_at'],r['creator_username'],r['approver_username'],r['updated_at'],r.get('supersedes_id')])

    if include_audit:
        aws=wb.create_sheet('Audit');aws.append(['عملیات','عامل','جزئیات','زمان'])
        with get_db() as db:audits=db.execute("SELECT a.action,COALESCE(u.username,u.email,'-') actor,a.details,a.created_at FROM audit_logs a LEFT JOIN users u ON u.id=a.user_id ORDER BY a.id DESC LIMIT ?",(EXPORT_ROW_LIMIT,)).fetchall()
        for r in audits:aws.append([r['action'],r['actor'],r['details'],r['created_at']])

    summary['B3']=f'=COUNTA(Users!B2:B{user_end})'
    summary['B5']=f'=COUNTA(Questions!A2:A{q_end})'
    summary['B6']=f'=Users!G{total_row}'
    summary['B7']=f'=Users!H{total_row}'
    summary['B8']=f'=Users!I{total_row}'
    summary['B9']=f'=Users!J{total_row}'
    summary['B10']='=COUNTIF(Knowledge_Gaps!E:E,"open")'
    summary['B11']='=COUNTIF(Training!F:F,"active")'
    summary.column_dimensions['A'].width=34;summary.column_dimensions['B'].width=28
    for sheet in wb.worksheets:_excel_style_sheet(sheet)
    wb.calculation.fullCalcOnLoad=True;wb.calculation.forceFullCalc=True;wb.calculation.calcMode='auto'
    buffer=io.BytesIO();wb.save(buffer);return buffer.getvalue()


@app.get('/api/v1/manager/reports/organization.xlsx')
def organization_excel_report(user:dict[str,Any]=Depends(require_roles('manager','admin'))) -> StreamingResponse:
    payload=build_excel_report(include_audit=False);filename=f"barsan-manager-report-{datetime.now(timezone.utc).date().isoformat()}.xlsx"
    return StreamingResponse(iter([payload]),media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',headers={'Content-Disposition':f'attachment; filename="{filename}"'})


@app.get('/api/v1/admin/reports/full.xlsx')
def admin_full_excel_report(owner:dict[str,Any]=Depends(require_owner)) -> StreamingResponse:
    payload=build_excel_report(include_audit=True);filename=f"barsan-owner-full-report-{datetime.now(timezone.utc).date().isoformat()}.xlsx"
    return StreamingResponse(iter([payload]),media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',headers={'Content-Disposition':f'attachment; filename="{filename}"'})




@app.get("/api/v1/manager/analytics/response-sources")
def response_source_analytics(
    days: int = 30,
    user: dict[str, Any] = Depends(require_roles("manager", "admin")),
) -> dict[str, Any]:
    return response_source_stats(days)



@app.get("/api/v1/manager/analytics/charts")
def analytics_charts(
    days: int = 30,
    user: dict[str, Any] = Depends(require_roles("manager", "admin")),
) -> dict[str, Any]:
    days = max(7, min(days, 180))
    start_dt = datetime.now(timezone.utc) - timedelta(days=days - 1)
    start_iso = start_dt.isoformat()
    date_keys = [
        (start_dt + timedelta(days=offset)).date().isoformat()
        for offset in range(days)
    ]

    with get_db() as db:
        question_rows = db.execute(
            """
            SELECT substr(created_at, 1, 10) AS day, COUNT(*) AS questions
            FROM messages
            WHERE role = 'user' AND created_at >= ?
            GROUP BY day
            """,
            (start_iso,),
        ).fetchall()
        usage_rows = db.execute(
            """
            SELECT substr(created_at, 1, 10) AS day,
                   COALESCE(SUM(total_tokens), 0) AS tokens,
                   CAST(COALESCE(AVG(response_ms), 0) AS INTEGER) AS avg_response_ms
            FROM usage_events
            WHERE created_at >= ?
            GROUP BY day
            """,
            (start_iso,),
        ).fetchall()
        status_rows = db.execute(
            """
            SELECT COALESCE(status, 'unknown') AS label, COUNT(*) AS value
            FROM messages
            WHERE role = 'assistant' AND created_at >= ?
            GROUP BY status ORDER BY value DESC
            """,
            (start_iso,),
        ).fetchall()
        role_rows = db.execute(
            """
            SELECT role AS label, COUNT(*) AS value
            FROM users WHERE is_active = 1
            GROUP BY role ORDER BY value DESC
            """
        ).fetchall()
        training_rows = db.execute(
            """
            SELECT status AS label, COUNT(*) AS value
            FROM training_rules GROUP BY status ORDER BY value DESC
            """
        ).fetchall()
        gap_rows = db.execute(
            """
            SELECT status AS label, COALESCE(SUM(occurrence_count), 0) AS value
            FROM knowledge_gaps GROUP BY status ORDER BY value DESC
            """
        ).fetchall()
        audit_rows = db.execute(
            """
            SELECT substr(created_at, 1, 10) AS day, COUNT(*) AS events
            FROM audit_logs WHERE created_at >= ?
            GROUP BY day
            """,
            (start_iso,),
        ).fetchall()

    q_map = {row['day']: int(row['questions']) for row in question_rows}
    u_map = {
        row['day']: {
            'tokens': int(row['tokens'] or 0),
            'avg_response_ms': int(row['avg_response_ms'] or 0),
        }
        for row in usage_rows
    }
    a_map = {row['day']: int(row['events']) for row in audit_rows}
    daily = [
        {
            'date': day,
            'label': day[5:].replace('-', '/'),
            'questions': q_map.get(day, 0),
            'tokens': u_map.get(day, {}).get('tokens', 0),
            'avg_response_ms': u_map.get(day, {}).get('avg_response_ms', 0),
            'admin_events': a_map.get(day, 0),
        }
        for day in date_keys
    ]

    top_users = [
        {
            'label': row.get('username') or row.get('email') or row.get('name') or '-',
            'tokens': int(row.get('total_tokens') or 0),
            'questions': int(row.get('question_count') or 0),
        }
        for row in user_analytics({'role': 'admin'})[:8]
    ]
    source_summary=response_source_stats(days)
    return {
        'days': days,
        'daily': daily,
        'top_users': top_users,
        'answer_status': [dict(row) for row in status_rows],
        'response_sources': source_summary['items'],
        'response_source_summary': {k:v for k,v in source_summary.items() if k!='items'},
        'roles': [dict(row) for row in role_rows],
        'training_status': [dict(row) for row in training_rows],
        'knowledge_gap_status': [dict(row) for row in gap_rows],
    }

from ui_templates import MAIN_HTML, WIDGET_HTML



@app.get('/', response_class=HTMLResponse)
def index() -> str:
    return MAIN_HTML


@app.get('/widget', response_class=HTMLResponse)
def widget() -> str:
    return WIDGET_HTML


@app.get('/widget.js', response_class=PlainTextResponse)
def widget_js() -> str:
    return f"""
(function(){{
  var b=document.createElement('button');
  b.textContent='پشتیبانی';
  b.style='position:fixed;bottom:20px;left:20px;z-index:2147483647;padding:12px 18px;border:0;border-radius:999px;background:#b99745;font-weight:bold;cursor:pointer';
  var f=document.createElement('iframe');
  f.src='{PUBLIC_BASE_URL}/widget';
  f.style='display:none;position:fixed;bottom:75px;left:20px;width:360px;max-width:calc(100vw - 30px);height:460px;border:0;border-radius:16px;z-index:2147483647;box-shadow:0 15px 50px #0008';
  b.onclick=function(){{f.style.display=f.style.display==='none'?'block':'none'}};
  document.body.appendChild(f);document.body.appendChild(b);
}})();
""".strip()


@app.exception_handler(Exception)
async def unhandled(_: Request, exc: Exception):
    if isinstance(exc, HTTPException):
        raise exc
    return JSONResponse({'detail': 'خطای داخلی سرور رخ داد.', 'type': exc.__class__.__name__}, status_code=500)
