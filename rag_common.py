"""Utilitas bersama untuk konfigurasi, embedding Gemini, dan ChromaDB lokal."""

from __future__ import annotations

import logging
import os
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Sequence

import chromadb
from chromadb.api.models.Collection import Collection
from dotenv import load_dotenv
from google import genai
from google.genai import types

logger = logging.getLogger(__name__)

# Disesuaikan agar aman di bawah batas Free Tier 30.000 TPM & 100 RPM.
MAX_EMBED_BATCH_SIZE = 15


@dataclass(frozen=True)
class Settings:
    """Konfigurasi aplikasi yang dimuat dari environment variables / file .env."""

    gemini_api_key: str
    telegram_bot_token: str
    dokumen_dir: Path
    chroma_db_dir: Path
    collection_name: str
    embedding_model: str
    chat_model: str
    chunk_size: int
    chunk_overlap: int
    top_k: int


def load_settings(*, require_telegram_token: bool = False) -> Settings:
    """Memuat dan memvalidasi konfigurasi dari .env dan environment."""
    load_dotenv()

    gemini_api_key = os.getenv("GEMINI_API_KEY", "").strip()
    telegram_bot_token = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()

    if not gemini_api_key:
        raise ValueError(
            "GEMINI_API_KEY belum diatur. Salin .env.example menjadi .env lalu isi GEMINI_API_KEY."
        )
    if require_telegram_token and not telegram_bot_token:
        raise ValueError(
            "TELEGRAM_BOT_TOKEN belum diatur. Salin .env.example menjadi .env lalu isi TELEGRAM_BOT_TOKEN."
        )

    chunk_size = max(300, int(os.getenv("CHUNK_SIZE", "1200")))
    chunk_overlap = max(0, min(chunk_size // 2, int(os.getenv("CHUNK_OVERLAP", "200"))))
    top_k = max(1, int(os.getenv("TOP_K", "8")))

    return Settings(
        gemini_api_key=gemini_api_key,
        telegram_bot_token=telegram_bot_token,
        dokumen_dir=Path(os.getenv("DOKUMEN_DIR", "./dokumen")),
        chroma_db_dir=Path(os.getenv("CHROMA_DB_DIR", "./chroma_db")),
        collection_name=os.getenv("CHROMA_COLLECTION_NAME", "pedoman_bps").strip()
        or "pedoman_bps",
        embedding_model=os.getenv("EMBEDDING_MODEL", "gemini-embedding-001").strip()
        or "gemini-embedding-001",
        chat_model=os.getenv("CHAT_MODEL", "gemini-2.5-flash").strip()
        or "gemini-2.5-flash",
        chunk_size=chunk_size,
        chunk_overlap=chunk_overlap,
        top_k=top_k,
    )


def create_genai_client(api_key: str) -> genai.Client:
    """Membuat instance Google GenAI client."""
    return genai.Client(api_key=api_key)


def _is_retryable_error(exc: Exception) -> bool:
    """Menentukan apakah error API bersifat sementara (rate limit / jaringan)."""
    msg = str(exc).lower()
    retry_markers = (
        "429",
        "resource_exhausted",
        "quota",
        "rate limit",
        "503",
        "unavailable",
        "timeout",
        "timed out",
        "connection",
    )
    return any(marker in msg for marker in retry_markers)


def _format_embedding_error(model: str, exc: Exception) -> RuntimeError:
    """Menyusun pesan error yang jelas apabila model embedding gagal dipanggil."""
    msg = str(exc)
    if "404" in msg or "not_found" in msg.lower() or "not found" in msg.lower():
        return RuntimeError(
            f"Model embedding '{model}' tidak ditemukan oleh Gemini API (404). "
            "Catatan: model legacy 'text-embedding-004' telah dihentikan oleh Google pada Januari 2026. "
            "Ubah EMBEDDING_MODEL di file .env ke 'gemini-embedding-001' lalu jalankan ulang 'python ingest.py --rebuild'."
        )
    return RuntimeError(f"Gagal membuat embedding menggunakan model '{model}': {exc}")


def embed_texts(
    client: genai.Client,
    texts: Sequence[str],
    *,
    model: str,
    task_type: str,
    max_retries: int = 8,
    inter_batch_delay: float = 10.0,
) -> list[list[float]]:
    """Menghasilkan vector embedding secara batch dengan jeda aman & exponential backoff."""
    if not texts:
        return []

    all_embeddings: list[list[float]] = []
    for batch_idx, start in enumerate(range(0, len(texts), MAX_EMBED_BATCH_SIZE)):
        if batch_idx > 0 and inter_batch_delay > 0:
            time.sleep(inter_batch_delay)
        batch = list(texts[start : start + MAX_EMBED_BATCH_SIZE])
        delay = 25.0
        for attempt in range(1, max_retries + 1):
            try:
                response = client.models.embed_content(
                    model=model,
                    contents=batch,
                    config=types.EmbedContentConfig(task_type=task_type),
                )
                all_embeddings.extend(
                    list(emb.values) for emb in (response.embeddings or [])
                )
                break
            except Exception as exc:
                if attempt < max_retries and _is_retryable_error(exc):
                    logger.warning(
                        "Rate limit / gangguan sementara saat embedding (percobaan %d/%d). Menunggu %.1f detik... (%s)",
                        attempt,
                        max_retries,
                        delay,
                        exc,
                    )
                    time.sleep(delay)
                    delay = min(delay + 20.0, 65.0)
                    continue
                raise _format_embedding_error(model, exc) from exc

    if len(all_embeddings) != len(texts):
        raise RuntimeError(
            f"Jumlah embedding ({len(all_embeddings)}) tidak sesuai jumlah teks ({len(texts)})."
        )
    return all_embeddings


def get_chroma_client(chroma_db_dir: Path) -> chromadb.PersistentClient:
    """Membuka atau membuat direktori ChromaDB persisten lokal."""
    chroma_db_dir.mkdir(parents=True, exist_ok=True)
    return chromadb.PersistentClient(path=str(chroma_db_dir))


def get_or_create_collection(
    chroma_client: chromadb.PersistentClient,
    collection_name: str,
    *,
    embedding_model: str,
) -> Collection:
    """Mengambil atau membuat koleksi ChromaDB dengan metrik cosine similarity."""
    return chroma_client.get_or_create_collection(
        name=collection_name,
        metadata={
            "hnsw:space": "cosine",
            "embedding_model": embedding_model,
        },
    )
