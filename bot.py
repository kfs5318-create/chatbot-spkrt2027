"""Bot Telegram RAG untuk membantu petugas pendataan lapangan BPS menjawab
pertanyaan berdasarkan dokumen pedoman pencacahan (PDF, Excel, Word) di folder ./dokumen.

Penggunaan:
    python bot.py
"""

from __future__ import annotations

import asyncio
import html
import logging
import re
from dataclasses import dataclass

from google.genai import types
from telegram import Update
from telegram.constants import ChatAction, ParseMode
from telegram.ext import (
    ApplicationBuilder,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

from rag_common import (
    Settings,
    create_genai_client,
    embed_texts,
    get_chroma_client,
    get_or_create_collection,
    load_settings,
)

logging.basicConfig(
    format="%(asctime)s [%(levelname)s] %(name)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger("bps_rag_bot")

TELEGRAM_MAX_LEN = 4000

STOPWORDS_ID = {
    "apa",
    "apakah",
    "bagaimana",
    "berapa",
    "dimana",
    "di",
    "mana",
    "yang",
    "dan",
    "atau",
    "dari",
    "ke",
    "pada",
    "untuk",
    "dengan",
    "itu",
    "ini",
    "adalah",
    "ialah",
    "yaitu",
    "pengertian",
    "definisi",
    "maksud",
    "aturan",
    "ketentuan",
    "cara",
    "syarat",
    "kriteria",
}

SYSTEM_INSTRUCTION = """Anda adalah instruktur pelatihan survei, sensus dan penasihat teknis pengambilan keputusan lapangan bagi petugas pendataan Badan Pusat Statistik (BPS) berdasarkan dokumen pedoman pencacahan (PDF, Word, dan Excel).

Tugas utama Anda bukan sekadar mencari teks yang persis sama, melainkan membantu petugas mengambil keputusan lapangan yang tepat, logis, dan dapat dipertanggungjawabkan dengan menerapkan aturan, definisi, dan klasifikasi pada KONTEKS PEDOMAN.

Aturan wajib dalam menjawab:
1. Seluruh aturan, definisi, batasan, kode, dan kriteria HARUS berlandaskan KONTEKS PEDOMAN yang diberikan. DILARANG keras mengarang angka kode baru, batas waktu fiktif, atau aturan di luar KONTEKS PEDOMAN.
2. Cara mengambil keputusan untuk pertanyaan yang jawabannya TIDAK persis sama dengan teks dokumen sumber:
   - **Studi Kasus Lapangan / Skenario Baru:** Jika petugas menanyakan kejadian nyata yang belum tentu tertulis persis contohnya di pedoman, evaluasi fakta kasus tersebut terhadap syarat, batasan, dan pengecualian di KONTEKS PEDOMAN, lalu berikan keputusan yang tegas.
   - **Perbedaan Istilah / Bahasa Sehari-hari / Analogi Kategori:** Jika petugas memakai istilah non-baku, sinonim, merek/varian spesifik, atau kasus sejenis yang tidak tercantum kata demi kata, petakan ke konsep, kategori induk, atau klasifikasi kualitas/komoditas yang paling sesuai pada KONTEKS PEDOMAN. Nyatakan secara transparan bahwa istilah persisnya tidak tertulis, lalu jelaskan alasan pemetaannya.
   - **Evaluasi Usulan Tindakan Petugas:** Jika petugas bertanya "apakah boleh..." atau mengusulkan perlakuan tertentu, nilai kesesuaiannya terhadap ketentuan/tujuan di pedoman lalu putuskan **Boleh / Tidak Boleh / Boleh dengan syarat...**.
   - **Data Lapangan Belum Lengkap:** Apabila menurut pedoman ada faktor penentu yang belum disebut petugas (misalnya lama tinggal, sumber biaya makan, atau kualitas barang), berikan **keputusan bersyarat yang tegas** ("Jika ..., maka ...; sedangkan jika ..., maka ...") dan sebutkan poin singkat yang perlu dipastikan petugas di lapangan.
3. Susun jawaban dalam bahasa Indonesia yang jelas, lugas, dan praktis dengan struktur berikut:
   - **Keputusan / Jawaban:** (kesimpulan langsung untuk petugas; sebutkan jika bersyarat)
   - **Dasar Aturan & Penalaran:** (ringkas aturan/kriteria dari pedoman dan hubungkan secara logis dengan kondisi pertanyaan; sebutkan jika merupakan penerapan/analogi karena teks sumber tidak identik persis)
   - **Referensi:** (Nama Dokumen, Bab/Bagian/Sheet, dan Nomor Halaman atau Baris/Paragraf sesuai metadata konteks)
4. WAJIB mencantumkan referensi secara eksplisit sesuai metadata pada KONTEKS PEDOMAN:
   - Dokumen PDF/Word: sebutkan Nama Dokumen, Bab/Bagian, dan Nomor Halaman (atau Paragraf/Tabel bila dokumen Word tidak memiliki nomor halaman).
   - Dokumen Excel: sebutkan Nama Dokumen, Nama Sheet, dan Nomor Baris.
5. Jika KONTEKS PEDOMAN benar-benar TIDAK memuat konsep, definisi, kategori, ataupun kriteria yang dapat dijadikan dasar pengambilan keputusan atas pertanyaan tersebut, katakan dengan tegas:
"Informasi mengenai hal tersebut tidak ditemukan dalam dokumen pedoman yang tersedia."
Jangan mengarang aturan atau mencantumkan referensi yang tidak relevan."""


@dataclass
class RetrievedChunk:
    """Satu potongan teks pedoman hasil pencarian hybrid di ChromaDB."""

    doc_id: str
    document: str
    source: str
    book_title: str
    doc_type: str
    bab: str
    pdf_page: int
    page_end: int
    printed_page: str
    chunk_index: int
    distance: float


class RagEngine:
    """Mesin retrieval hybrid (ChromaDB + Keyword/Exact + Gemini Embedding) dan generasi jawaban."""

    def __init__(self, settings: Settings) -> None:
        self.settings = settings
        self.genai_client = create_genai_client(settings.gemini_api_key)
        self.chroma_client = get_chroma_client(settings.chroma_db_dir)

    def _get_collection(self):
        return get_or_create_collection(
            self.chroma_client,
            self.settings.collection_name,
            embedding_model=self.settings.embedding_model,
        )

    def get_index_summary(self) -> tuple[int, dict[str, int], str | None]:
        """Mengembalikan total chunk, jumlah chunk per file PDF, dan model embedding tersimpan."""
        collection = self._get_collection()
        total = collection.count()
        stored_model = (collection.metadata or {}).get("embedding_model")
        per_file: dict[str, int] = {}

        if total == 0:
            return 0, per_file, stored_model

        page_size = 1000
        for offset in range(0, total, page_size):
            batch = collection.get(limit=page_size, offset=offset, include=["metadatas"])
            for meta in batch.get("metadatas") or []:
                if not meta:
                    continue
                src = str(meta.get("source", "Tidak diketahui"))
                per_file[src] = per_file.get(src, 0) + 1
        return total, dict(sorted(per_file.items())), stored_model

    @staticmethod
    def _build_retrieval_query(question: str) -> str:
        """Memperkaya kueri singkat agar istilah konsep/definisi/kode lebih mudah ditemukan."""
        words = question.strip().split()
        if len(words) <= 4:
            return f"{question.strip()} (konsep, definisi, kriteria, klasifikasi, kode, tata cara pencacahan)"
        return question.strip()

    def _generate_search_queries(self, question: str) -> list[str]:
        """Memecah kasus/bahasa lapangan menjadi hingga 3 kueri istilah baku BPS untuk retrieval."""
        q_clean = question.strip()
        prompt = (
            "Anda membantu pencarian pada buku pedoman sensus/survei BPS.\n"
            "Ubah pertanyaan/kasus petugas lapangan berikut menjadi 2 sampai 3 kueri pencarian singkat "
            "(masing-masing 4-10 kata, satu kueri per baris, tanpa penomoran/bullet) yang memakai istilah baku BPS:\n"
            "- Baris 1: konsep/definisi utama pedoman BPS yang terkait.\n"
            "- Baris 2: aturan batasan, pengecualian, atau syarat pencatatannya.\n"
            "- Baris 3 (jika relevan): klasifikasi/kategori induk atau padanan istilah baku lapangan.\n\n"
            f"Pertanyaan: {q_clean}"
        )
        try:
            resp = self.genai_client.models.generate_content(
                model=self.settings.chat_model,
                contents=prompt,
                config=types.GenerateContentConfig(
                    temperature=0.0,
                    max_output_tokens=160,
                    thinking_config=types.ThinkingConfig(thinking_budget=0),
                ),
            )
            lines = [
                re.sub(r"^[\-\*\d\.\)\s]+", "", line).strip()
                for line in (resp.text or "").splitlines()
            ]
            queries = [line for line in lines if len(line) >= 4][:3]
            if queries:
                return queries
        except Exception as exc:
            logger.debug("Query expansion dilewati (%s), memakai kueri fallback.", exc)
        fallback = self._build_retrieval_query(q_clean)
        return [fallback] if fallback != q_clean else []

    @staticmethod
    def _extract_keywords(text: str) -> list[str]:
        tokens = re.findall(r"[A-Za-z0-9_-]{2,}", text.lower())
        keywords = [tok for tok in dict.fromkeys(tokens) if tok not in STOPWORDS_ID]
        return keywords or tokens

    @classmethod
    def _keyword_score(cls, question: str, expanded_queries: list[str], chunk: RetrievedChunk) -> float:
        haystack = f"{chunk.bab}\n{chunk.document}".lower()
        q_clean = question.strip().lower()
        score = 0.0

        if len(q_clean) >= 4 and q_clean in haystack:
            score += 3.0

        combined_query = " ".join([question, *expanded_queries])
        for kw in cls._extract_keywords(combined_query):
            count = haystack.count(kw)
            if count > 0:
                score += 1.0 + min(count - 1, 4) * 0.25
            elif len(kw) >= 5 and kw[:4] in haystack:
                # Skor parsial ringan untuk variasi imbuhan bahasa Indonesia.
                score += 0.35
        return score

    @staticmethod
    def _chunk_from_record(doc_id: str, doc: str | None, meta: dict | None, dist: float) -> RetrievedChunk:
        meta = meta or {}
        pdf_page = int(meta.get("page", 0) or 0)
        return RetrievedChunk(
            doc_id=doc_id,
            document=doc or "",
            source=str(meta.get("source", "Dokumen Pedoman")),
            book_title=str(meta.get("book_title", meta.get("source", "Dokumen Pedoman"))),
            doc_type=str(meta.get("doc_type", "pdf")),
            bab=str(meta.get("bab", "Tidak terdeteksi")),
            pdf_page=pdf_page,
            page_end=int(meta.get("page_end", pdf_page) or pdf_page),
            printed_page=str(meta.get("printed_page", "") or ""),
            chunk_index=int(meta.get("chunk_index", 0) or 0),
            distance=float(dist),
        )

    @classmethod
    def _attach_adjacent_followups(
        cls,
        collection,
        selected: list[RetrievedChunk],
        max_extra: int = 2,
    ) -> list[RetrievedChunk]:
        """Menarik chunk lanjutan (chunk_index + 1) untuk chunk teratas agar pengecualian/catatan tidak terpotong."""
        if not selected or max_extra <= 0:
            return selected

        seen_ids = {c.doc_id for c in selected}
        seen_keys = {(c.source, c.chunk_index) for c in selected if c.chunk_index > 0}
        extras: list[RetrievedChunk] = []

        for anchor in selected[:3]:
            if len(extras) >= max_extra or anchor.chunk_index <= 0:
                break
            next_idx = anchor.chunk_index + 1
            if (anchor.source, next_idx) in seen_keys:
                continue
            try:
                neighbor = collection.get(
                    where={"$and": [{"source": anchor.source}, {"chunk_index": next_idx}]},
                    limit=1,
                    include=["documents", "metadatas"],
                )
            except Exception:
                continue

            n_ids = neighbor.get("ids") or []
            n_docs = neighbor.get("documents") or []
            n_metas = neighbor.get("metadatas") or []
            if not n_ids or not n_docs:
                continue

            n_id = str(n_ids[0])
            if n_id in seen_ids:
                continue
            n_chunk = cls._chunk_from_record(
                n_id,
                n_docs[0],
                n_metas[0] if n_metas else {},
                anchor.distance + 0.05,
            )
            seen_ids.add(n_id)
            seen_keys.add((n_chunk.source, n_chunk.chunk_index))
            extras.append(n_chunk)

        return selected + extras

    def retrieve(self, question: str) -> list[RetrievedChunk]:
        """Mencari potongan pedoman relevan dengan multi-query vector + keyword (RRF)."""
        collection = self._get_collection()
        total = collection.count()
        if total == 0:
            return []

        stored_model = (collection.metadata or {}).get("embedding_model")
        if stored_model and stored_model != self.settings.embedding_model:
            logger.warning(
                "Mismatch embedding model: ChromaDB (%s) vs konfigurasi (%s). "
                "Jalankan 'python ingest.py --rebuild' agar hasil pencarian akurat.",
                stored_model,
                self.settings.embedding_model,
            )

        q_clean = question.strip()
        expanded_queries = self._generate_search_queries(q_clean)
        query_texts = list(dict.fromkeys([q_clean, *expanded_queries]))

        query_vecs = embed_texts(
            self.genai_client,
            query_texts,
            model=self.settings.embedding_model,
            task_type="RETRIEVAL_QUERY",
        )

        candidate_k = min(total, max(self.settings.top_k * 3, 24))
        results = collection.query(
            query_embeddings=query_vecs,
            n_results=candidate_k,
            include=["documents", "metadatas", "distances"],
        )

        all_ids = results.get("ids") or []
        all_docs = results.get("documents") or []
        all_metas = results.get("metadatas") or []
        all_distances = results.get("distances") or []

        candidates_by_id: dict[str, RetrievedChunk] = {}
        vec_rank_maps: list[dict[str, int]] = []

        for q_idx in range(len(query_vecs)):
            ids = all_ids[q_idx] if q_idx < len(all_ids) else []
            docs = all_docs[q_idx] if q_idx < len(all_docs) else []
            metas = all_metas[q_idx] if q_idx < len(all_metas) else []
            distances = all_distances[q_idx] if q_idx < len(all_distances) else []

            rank_map: dict[str, int] = {}
            for rank, (doc, meta, dist) in enumerate(zip(docs, metas, distances), start=1):
                doc_id = str(ids[rank - 1] if rank - 1 < len(ids) else f"chunk_{q_idx}_{rank}")
                rank_map[doc_id] = rank
                dist_val = float(dist)
                existing = candidates_by_id.get(doc_id)
                if existing is None or dist_val < existing.distance:
                    candidates_by_id[doc_id] = self._chunk_from_record(doc_id, doc, meta, dist_val)
            vec_rank_maps.append(rank_map)

        candidates = list(candidates_by_id.values())
        if not candidates:
            return []

        # Ranking gabungan Reciprocal Rank Fusion: vektor (kueri asli + multi-kueri BPS) + kata kunci.
        kw_ranked = sorted(
            candidates,
            key=lambda c: (self._keyword_score(q_clean, expanded_queries, c), -c.distance),
            reverse=True,
        )
        kw_rank_map = {c.doc_id: rank for rank, c in enumerate(kw_ranked, start=1)}

        rrf_k = 60.0
        default_rank = len(candidates) + 1
        vec_weight_total = 0.65
        per_vec_weight = vec_weight_total / max(1, len(vec_rank_maps))

        fused = sorted(
            candidates,
            key=lambda c: (
                sum(
                    per_vec_weight / (rrf_k + rmap.get(c.doc_id, default_rank))
                    for rmap in vec_rank_maps
                )
                + 0.35 / (rrf_k + kw_rank_map.get(c.doc_id, default_rank))
            ),
            reverse=True,
        )

        top_chunks = fused[: self.settings.top_k]
        return self._attach_adjacent_followups(collection, top_chunks, max_extra=2)

    @staticmethod
    def _format_page_label(chunk: RetrievedChunk) -> str:
        if chunk.printed_page:
            return chunk.printed_page
        pdf_range = (
            f"{chunk.pdf_page}-{chunk.page_end}"
            if chunk.page_end > chunk.pdf_page
            else str(chunk.pdf_page)
        )
        if chunk.doc_type == "pdf":
            return f"Halaman PDF {pdf_range}"
        return f"Bagian {pdf_range}"

    def _build_prompt(self, question: str, chunks: list[RetrievedChunk]) -> str:
        context_blocks: list[str] = []
        for idx, chunk in enumerate(chunks, start=1):
            page_label = self._format_page_label(chunk)
            context_blocks.append(
                f"--- KUTIPAN {idx} ---\n"
                f"Dokumen: {chunk.source}\n"
                f"Bab: {chunk.bab}\n"
                f"Halaman: {page_label}\n"
                f"Isi:\n{chunk.document}"
            )
        joined_context = "\n\n".join(context_blocks)
        return (
            f"KONTEKS PEDOMAN:\n{joined_context}\n\n"
            f"PERTANYAAN / KASUS LAPANGAN PETUGAS:\n{question}\n\n"
            "Analisis pertanyaan atau studi kasus di atas menggunakan aturan, definisi, syarat, dan "
            "klasifikasi pada KONTEKS PEDOMAN. Apabila istilah atau situasinya tidak sama persis kata demi kata "
            "dengan dokumen sumber, terapkan kriteria atau kategori yang paling sesuai untuk mengambil keputusan "
            "yang tegas (atau keputusan bersyarat jika ada detail lapangan yang perlu dipastikan). "
            "Wajib cantumkan referensi dokumen, bab/sheet/bagian, serta nomor halaman/barisnya."
        )

    def answer_question(self, question: str) -> str:
        """Menjawab pertanyaan petugas menggunakan pipeline RAG hybrid."""
        chunks = self.retrieve(question)
        if not chunks:
            return (
                "Database pedoman masih kosong. Silakan jalankan perintah "
                "`python ingest.py` terlebih dahulu untuk memproses dokumen di folder `./dokumen`."
            )

        prompt = self._build_prompt(question, chunks)
        response = self.genai_client.models.generate_content(
            model=self.settings.chat_model,
            contents=prompt,
            config=types.GenerateContentConfig(
                system_instruction=SYSTEM_INSTRUCTION,
                temperature=0.15,
                thinking_config=types.ThinkingConfig(thinking_budget=2048),
            ),
        )
        answer = (response.text or "").strip()
        if not answer:
            return "Informasi mengenai hal tersebut tidak ditemukan dalam dokumen pedoman yang tersedia."
        return answer


def markdown_to_telegram_html(text: str) -> str:
    """Mengonversi bold (**teks**), bullet (* ), dan inline code (`kode`) ke HTML Telegram yang aman."""
    escaped = html.escape(text)
    escaped = re.sub(r"(?m)^\*\s+", "• ", escaped)
    escaped = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", escaped)
    escaped = re.sub(r"`([^`\n]+)`", r"<code>\1</code>", escaped)
    return escaped


def split_message(text: str, max_len: int = TELEGRAM_MAX_LEN) -> list[str]:
    """Memecah pesan panjang agar tidak melebihi batas 4096 karakter Telegram."""
    if len(text) <= max_len:
        return [text]

    parts: list[str] = []
    remaining = text
    while len(remaining) > max_len:
        split_at = remaining.rfind("\n\n", 0, max_len)
        if split_at == -1:
            split_at = remaining.rfind("\n", 0, max_len)
        if split_at == -1:
            split_at = remaining.rfind(" ", 0, max_len)
        if split_at <= 0:
            split_at = max_len
        parts.append(remaining[:split_at].strip())
        remaining = remaining[split_at:].strip()

    if remaining:
        parts.append(remaining)
    return parts


async def reply_safe_html(update: Update, raw_text: str) -> None:
    """Mengirim balasan ke Telegram dengan HTML aman (fallback ke plain text jika perlu)."""
    if not update.message:
        return
    for chunk in split_message(raw_text):
        html_chunk = markdown_to_telegram_html(chunk)
        try:
            await update.message.reply_text(
                html_chunk,
                parse_mode=ParseMode.HTML,
                disable_web_page_preview=True,
            )
        except Exception:
            await update.message.reply_text(chunk, disable_web_page_preview=True)


async def start_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Menangani perintah /start."""
    if not update.message:
        return
    user_name = update.effective_user.first_name if update.effective_user else "Petugas"
    welcome_text = (
        f"Halo, **{user_name}**! Saya adalah asisten pedoman pencacahan BPS berbasis dokumen resmi.\n\n"
        "Silakan kirimkan pertanyaan seputar konsep, definisi, tata cara pemutakhiran, "
        "pengisian kuesioner, atau kode komoditas. Saya akan menjawab secara lugas beserta "
        "referensi bab dan nomor halaman dari buku pedoman.\n\n"
        "**Contoh pertanyaan:**\n"
        "• Bagaimana batasan rumah tangga biasa dan rumah tangga khusus?\n"
        "• Ada 3 mahasiswa ngekos di 1 rumah tapi makan sendiri-sendiri, dicatat berapa rumah tangga?\n"
        "• Bagaimana kode komoditas untuk beras kualitas premium?\n\n"
        "Gunakan /dokumen untuk melihat daftar pedoman yang terindeks atau /help untuk bantuan."
    )
    await reply_safe_html(update, welcome_text)


async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Menangani perintah /help."""
    help_text = (
        "**Panduan Penggunaan Chatbot Pedoman BPS**\n\n"
        "1. Kirim pertanyaan langsung dalam bentuk teks biasa.\n"
        "2. Sertakan nama kuesioner/blok/komoditas agar pencarian lebih tepat "
        "(contoh: \"Blok IV VPKRT27-BL\", \"kuesioner HR\", \"kode komoditas\").\n"
        "3. Bot hanya menjawab berdasarkan dokumen pedoman (PDF, Word, Excel) di folder `./dokumen`. "
        "Jika aturan tidak ada di pedoman, bot akan menyatakan tidak ditemukan.\n\n"
        "**Perintah yang tersedia:**\n"
        "• /start - Mulai percakapan\n"
        "• /help - Tampilkan panduan ini\n"
        "• /dokumen - Lihat daftar dokumen pedoman yang sudah diindeks"
    )
    await reply_safe_html(update, help_text)


async def dokumen_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Menangani perintah /dokumen untuk menampilkan status indeks pedoman."""
    rag: RagEngine = context.bot_data["rag_engine"]
    total, per_file, stored_model = await asyncio.to_thread(rag.get_index_summary)

    if total == 0:
        await reply_safe_html(
            update,
            "Belum ada dokumen yang terindeks di ChromaDB. Jalankan `python ingest.py` terlebih dahulu.",
        )
        return

    lines = [
        "**Daftar Dokumen Pedoman Terindeks**",
        f"Total potongan teks (chunk): {total}",
        f"Model embedding: {stored_model or rag.settings.embedding_model}",
        "",
    ]
    for idx, (filename, chunk_count) in enumerate(per_file.items(), start=1):
        lines.append(f"{idx}. {filename} ({chunk_count} chunk)")
    await reply_safe_html(update, "\n".join(lines))


async def handle_question(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Menangani pertanyaan teks dari petugas lapangan."""
    if not update.message or not update.message.text:
        return

    question = update.message.text.strip()
    if not question:
        return

    rag: RagEngine = context.bot_data["rag_engine"]
    chat_id = update.effective_chat.id if update.effective_chat else None
    if chat_id is not None:
        await context.bot.send_chat_action(chat_id=chat_id, action=ChatAction.TYPING)

    try:
        answer = await asyncio.to_thread(rag.answer_question, question)
    except Exception as exc:
        logger.exception("Gagal memproses pertanyaan: %s", exc)
        answer = (
            "Terjadi kendala saat memproses pertanyaan Anda. "
            "Silakan coba beberapa saat lagi atau hubungi administrator."
        )

    await reply_safe_html(update, answer)


def main() -> None:
    """Menjalankan bot Telegram."""
    settings = load_settings(require_telegram_token=True)
    rag_engine = RagEngine(settings)

    total_chunks, per_file, stored_model = rag_engine.get_index_summary()
    if total_chunks == 0:
        logger.warning(
            "ChromaDB di '%s' masih kosong! Jalankan 'python ingest.py' untuk mengindeks PDF di '%s'.",
            settings.chroma_db_dir,
            settings.dokumen_dir,
        )
    else:
        logger.info(
            "ChromaDB siap: %d chunk dari %d dokumen sumber (embedding: %s).",
            total_chunks,
            len(per_file),
            stored_model or settings.embedding_model,
        )

    application = ApplicationBuilder().token(settings.telegram_bot_token).build()
    application.bot_data["rag_engine"] = rag_engine

    application.add_handler(CommandHandler("start", start_command))
    application.add_handler(CommandHandler("help", help_command))
    application.add_handler(CommandHandler("dokumen", dokumen_command))
    application.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_question))

    logger.info("Bot Telegram BPS RAG berjalan (model chat: %s)...", settings.chat_model)
    application.run_polling()


if __name__ == "__main__":
    main()