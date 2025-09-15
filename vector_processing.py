"""
vector_processing.py — document chunking and embedding.

The DocumentProcessor class handles purely local operations:
  - structural chunking with sentence overlap
  - semantic refinement (merging adjacent similar chunks)
  - sentence-transformer embeddings

GPT-based title/keyword generation has been moved to main.py so the
OpenAI key is managed centrally by the orchestrator.
"""

import nltk
import os
import numpy as np
from typing import List, Dict, Optional
from sentence_transformers import SentenceTransformer
from nltk.tokenize import sent_tokenize, word_tokenize
from nltk.corpus import stopwords
from nltk.stem import WordNetLemmatizer
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

current_dir = os.path.dirname(os.path.abspath(__file__))
nltk_data_dir = os.path.join(current_dir, "nltk_data")
nltk.data.path.append(nltk_data_dir)


class DocumentChunk:
    def __init__(self, text: str, start_idx: int, end_idx: int):
        self.text = text
        self.start_idx = start_idx
        self.end_idx = end_idx
        self.title: Optional[str] = None
        self.keywords: List[str] = []
        self.embedding: Optional[np.ndarray] = None
        self.combined_embedding: Optional[np.ndarray] = None
        self.category: Optional[str] = None
        self.description: Optional[str] = None


class DocumentProcessor:
    def __init__(
        self,
        embedding_model: str = "sentence-transformers/all-MiniLM-L6-v2",
        target_chunk_size: int = 1500,
        overlap_size: int = 150,
    ):
        self.target_chunk_size = target_chunk_size
        self.overlap_size = overlap_size

        cache_dir = os.path.expanduser("~/.cache/huggingface")
        self.embedding_model = SentenceTransformer(
            embedding_model, cache_folder=cache_dir
        )

        self.stop_words = set(stopwords.words("english"))
        self.lemmatizer = WordNetLemmatizer()

    def process_document(
        self, text: str, metadata: Dict = None
    ) -> List[DocumentChunk]:
        """
        Chunk and embed a document.

        Parameters
        ----------
        text     : raw extracted text
        metadata : optional dict with keys 'category', 'title', 'keywords'
                   (already resolved by the calling pipeline via GPT)

        Returns a list of DocumentChunk objects with embeddings set.
        The caller is responsible for persisting them via local_db.
        """
        category = (metadata or {}).get("category", "Document")
        suggested_title = (metadata or {}).get("suggested_title", "")
        keywords_str = (metadata or {}).get("keywords", "")
        keywords_list = [k.strip() for k in keywords_str.split(",") if k.strip()]

        initial_chunks = self._structural_chunking(text)
        refined_chunks = self._semantic_refinement(initial_chunks)

        processed: List[DocumentChunk] = []
        for chunk in refined_chunks:
            chunk.category = category

            # Use NLP-based keywords as fallback; prefer the file-level ones
            if keywords_list:
                chunk.keywords = keywords_list
            else:
                chunk.keywords = self._extract_keywords_nlp(chunk.text)

            chunk.title = suggested_title or f"{category} excerpt"

            # Prepend title/keywords so embedding captures metadata context
            chunk.text = (
                f"Title: {chunk.title}\n"
                f"Keywords: {', '.join(chunk.keywords)}\n\n"
                f"{chunk.text}"
            )

            chunk.embedding = self._get_embedding(chunk.text)
            combined_text = (
                f"{chunk.title} {' '.join(chunk.keywords)} {chunk.text}"
            )
            chunk.combined_embedding = self._get_embedding(combined_text)

            processed.append(chunk)

        return processed

    # ── private helpers ───────────────────────────────────────────────────────

    def _structural_chunking(self, text: str) -> List[DocumentChunk]:
        chunks: List[DocumentChunk] = []
        sentences = sent_tokenize(text)
        current_chunk: List[str] = []
        current_size = 0
        start_idx = 0

        for sentence in sentences:
            sentence_size = len(word_tokenize(sentence))

            if current_size + sentence_size > self.target_chunk_size and current_chunk:
                chunk_text = " ".join(current_chunk)
                chunks.append(
                    DocumentChunk(chunk_text, start_idx, start_idx + len(chunk_text))
                )
                overlap_text = " ".join(current_chunk[-2:])
                current_chunk = [overlap_text, sentence]
                current_size = len(word_tokenize(overlap_text)) + sentence_size
                start_idx = start_idx + len(chunk_text) - len(overlap_text)
            else:
                current_chunk.append(sentence)
                current_size += sentence_size

        if current_chunk:
            chunk_text = " ".join(current_chunk)
            chunks.append(
                DocumentChunk(chunk_text, start_idx, start_idx + len(chunk_text))
            )

        return chunks

    def _semantic_refinement(
        self, chunks: List[DocumentChunk]
    ) -> List[DocumentChunk]:
        refined: List[DocumentChunk] = []
        i = 0
        while i < len(chunks):
            current = chunks[i]
            if i < len(chunks) - 1:
                nxt = chunks[i + 1]
                similarity = self._compute_semantic_similarity(current.text, nxt.text)
                if similarity > 0.8:
                    merged = DocumentChunk(
                        current.text + " " + nxt.text,
                        current.start_idx,
                        nxt.end_idx,
                    )
                    refined.append(merged)
                    i += 2
                    continue
            refined.append(current)
            i += 1
        return refined

    def _compute_semantic_similarity(self, text1: str, text2: str) -> float:
        e1 = self._get_embedding(text1)
        e2 = self._get_embedding(text2)
        return float(cosine_similarity([e1], [e2])[0][0])

    def _extract_keywords_nlp(self, text: str) -> List[str]:
        tokens = word_tokenize(text.lower())
        tokens = [
            self.lemmatizer.lemmatize(t)
            for t in tokens
            if t.isalnum() and t not in self.stop_words
        ]
        if not tokens:
            return []
        vectorizer = TfidfVectorizer(ngram_range=(1, 2), max_features=10)
        tfidf_matrix = vectorizer.fit_transform([" ".join(tokens)])
        feature_names = vectorizer.get_feature_names_out()
        scores = tfidf_matrix.toarray()[0]
        sorted_idx = np.argsort(scores)[::-1]
        return [feature_names[idx] for idx in sorted_idx[:7]]

    def _get_embedding(self, text: str) -> np.ndarray:
        return self.embedding_model.encode(text)

    def vectorize_question(self, question: str) -> np.ndarray:
        return self.embedding_model.encode(question)
