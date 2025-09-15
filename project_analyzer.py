"""
project_analyzer.py — AI-powered project analysis using local SQLite storage.

All database queries have been replaced with local_db calls.
The class no longer requires a SQLAlchemy session; it receives the
project_dir (Path) and project_id (str) directly.
"""

from typing import List, Dict, Tuple, Optional, Any
from pathlib import Path
import numpy as np
import json

from openai import AsyncOpenAI
from sklearn.metrics.pairwise import cosine_similarity

from vector_processing import DocumentProcessor
import local_db


class ProjectAnalyzer:
    def __init__(self, project_dir: Path, openai_client: AsyncOpenAI):
        self.project_dir = project_dir
        self.client = openai_client
        self.doc_processor = DocumentProcessor()

        with open("query_mappings.json", "r") as f:
            self.query_mappings = json.load(f)

    # ── OpenAI helper ─────────────────────────────────────────────────────────

    async def call_openai_with_retry(
        self, content: str, prompt: str, max_retries: int = 3
    ) -> str:
        for attempt in range(max_retries):
            try:
                response = await self.client.chat.completions.create(
                    model="gpt-4.1-mini",
                    messages=[
                        {
                            "role": "user",
                            "content": f"{prompt}\n\nContent: {content}",
                        }
                    ],
                    temperature=0,
                    max_tokens=10000,
                )
                return response.choices[0].message.content.strip()
            except Exception as e:
                print(f"OpenAI API error (attempt {attempt + 1}): {e}")
                if attempt == max_retries - 1:
                    return "NA"

    # ── Chunk retrieval (local SQLite) ────────────────────────────────────────

    def get_all_chunks_info(self, project_id: str) -> List[Dict]:
        """Return all chunks for a project with file metadata."""
        return local_db.get_all_chunks_info(self.project_dir, project_id)

    def get_chunks_by_ids(self, chunk_ids: List[str]) -> List[Dict]:
        return local_db.get_chunks_by_ids(self.project_dir, chunk_ids)

    async def get_relevant_chunk_ids(
        self, chunks_info: List[Dict], purpose: str
    ) -> List[str]:
        chunks_context = "\n".join(
            f"ID: {chunk['id']}\nTitle: {chunk['chunk_title']}\nFile: {chunk['original_filename']}\n"
            for chunk in chunks_info
        )
        prompt = (
            f"Based on the following list of document chunks, return exactly 5 chunk IDs "
            f"that would be most relevant for {purpose}.\n"
            "Return only the IDs in a comma-separated format, nothing else.\n"
            "If you cannot identify relevant chunks, return 'NA'."
        )
        response = await self.call_openai_with_retry(chunks_context, prompt)
        if response == "NA":
            return []
        return [id_.strip() for id_ in response.split(",")][:3]

    async def get_relevant_chunks_for_question(
        self, project_id: str, question: str, top_n: int = 3
    ) -> List[Dict]:
        """Vector-similarity search against local embeddings."""
        question_vector = self.doc_processor.vectorize_question(question)
        chunks_info = self.get_all_chunks_info(project_id)

        similarities: List[Tuple[Dict, float]] = []
        for chunk in chunks_info:
            raw = chunk.get("embedding")
            if raw is None:
                continue
            chunk_vector = local_db.deserialize_vector(raw)
            sim = float(cosine_similarity([question_vector], [chunk_vector])[0][0])
            similarities.append((chunk, sim))

        similarities.sort(key=lambda x: x[1], reverse=True)
        return [c for c, _ in similarities[:top_n]]

    # ── High-level analysis methods ───────────────────────────────────────────

    async def create_project_summary(self, project_id: str) -> str:
        """
        Build a summary that covers the WHOLE project, not just one document.

        Strategy:
        1. Score every chunk by similarity to a broad 'project overview' query.
        2. Pick the best chunk from each unique file (ensures breadth across docs).
        3. Also add the top-4 overall chunks regardless of file.
        4. Deduplicate, take up to 8 chunks, and ask GPT to summarise the project.
        """
        all_chunks = self.get_all_chunks_info(project_id)
        if not all_chunks:
            return "NA"

        query = (
            "project overview investment opportunity technology "
            "business model scale location development stage"
        )
        question_vector = self.doc_processor.vectorize_question(query)

        scored = []
        for chunk in all_chunks:
            raw = chunk.get("embedding")
            if raw is None:
                continue
            vec = local_db.deserialize_vector(raw)
            sim = float(cosine_similarity([question_vector], [vec])[0][0])
            scored.append((chunk, sim))

        scored.sort(key=lambda x: x[1], reverse=True)

        # One best chunk per file
        seen_files: set = set()
        diverse: List[Dict] = []
        for chunk, _ in scored:
            fname = chunk.get("original_filename", "unknown")
            if fname not in seen_files:
                seen_files.add(fname)
                diverse.append(chunk)
            if len(diverse) >= 6:
                break

        # Top-4 overall (may overlap with diverse — deduplicate by id)
        seen_ids = {c["id"] for c in diverse}
        for chunk, _ in scored[:4]:
            if chunk["id"] not in seen_ids:
                diverse.append(chunk)
                seen_ids.add(chunk["id"])

        combined = "\n\n---\n\n".join(c["chunk_text"] for c in diverse[:8])

        prompt = (
            "You are analysing an infrastructure investment project. "
            "The excerpts below come from several different project documents. "
            "Write a concise, comprehensive summary of THE PROJECT ITSELF — "
            "covering: what it is, where it is located, what technology it uses, "
            "its scale, its development stage, and its investment proposition. "
            "Do NOT summarise any single study or document — summarise the overall project. "
            "Maximum 700 characters. Return only the summary text."
        )
        return await self.call_openai_with_retry(combined, prompt)

    async def extract_technology(self, project_id: str) -> str:
        chunks_info = self.get_all_chunks_info(project_id)
        relevant_ids = await self.get_relevant_chunk_ids(
            chunks_info,
            "understanding the project's technology and technical specifications",
        )
        if not relevant_ids:
            return "NA"
        relevant_chunks = self.get_chunks_by_ids(relevant_ids)
        combined_text = "\n".join(c["chunk_text"] for c in relevant_chunks)
        prompt = (
            "Describe the key technology aspects of the project concisely. "
            "Return only the description, maximum 50 words, no additional commentary."
        )
        return await self.call_openai_with_retry(combined_text, prompt)

    async def analyze_development_stage(self, project_id: str) -> str:
        chunks_info = self.get_all_chunks_info(project_id)
        relevant_ids = await self.get_relevant_chunk_ids(
            chunks_info,
            "understanding the current development stage, permits, and outstanding items",
        )
        if not relevant_ids:
            return "NA"
        relevant_chunks = self.get_chunks_by_ids(relevant_ids)
        combined_text = "\n".join(c["chunk_text"] for c in relevant_chunks)
        prompt = (
            "Provide a concise description of the project's current development stage, "
            "including studies conducted/outstanding, land status, permits obtained/outstanding, "
            "grid connection status, and any pending approvals. "
            "Return only the description, maximum 700 characters."
        )
        return await self.call_openai_with_retry(combined_text, prompt)

    async def create_highlights(self, project_id: str) -> List[str]:
        chunks_info = self.get_all_chunks_info(project_id)
        relevant_ids = await self.get_relevant_chunk_ids(
            chunks_info,
            "identifying key highlights and unique selling points of the project",
        )
        if not relevant_ids:
            return ["NA"]
        relevant_chunks = self.get_chunks_by_ids(relevant_ids)
        combined_text = "\n".join(c["chunk_text"] for c in relevant_chunks)
        prompt = (
            "Create 7-8 key highlight points about the project. "
            "Return only the points separated by semicolons (;), no numbering or additional text."
        )
        response = await self.call_openai_with_retry(combined_text, prompt)
        if response == "NA":
            return ["NA"]
        return [p.strip() for p in response.split(";") if p.strip()]

    async def analyze_project(self, project_id: str) -> Dict:
        summary = await self.create_project_summary(project_id)
        technology = await self.extract_technology(project_id)
        dev_description = await self.analyze_development_stage(project_id)
        highlights = await self.create_highlights(project_id)
        return {
            "summary": summary,
            "technology": technology,
            "development_description": dev_description,
            "highlights": highlights,
        }

    # ── Structured query processing ───────────────────────────────────────────

    async def query_ai_for_answer(
        self, question: str, relevant_chunks: List[Dict]
    ) -> str:
        combined_text = "\n".join(c["chunk_text"] for c in relevant_chunks)
        prompt = f"Based on the following information, answer the question: {question}\nAnswer:"
        return await self.call_openai_with_retry(combined_text, prompt)

    async def process_queries(
        self,
        project_id: str,
        queries: Tuple[List[str], List[str]],
    ) -> Dict[str, Any]:
        project_queries, development_queries = queries
        results: Dict[str, Any] = {"project_info": {}, "development_info": {}}

        async def process_single_query(query: str, query_info: dict) -> Any:
            relevant_chunks = await self.get_relevant_chunks_for_question(
                project_id, query
            )
            answer = await self.query_ai_for_answer(query, relevant_chunks)
            cleaned = self.validate_and_clean_json(answer)
            if cleaned == "NA":
                return None
            try:
                data = json.loads(cleaned)
                if query_info["key"] == "location":
                    return {
                        "location_name": data.get("location_name"),
                        "location_notes": data.get("location_notes"),
                    }
                return data.get(query_info["key"])
            except json.JSONDecodeError:
                return None

        for query, (_, query_info) in zip(
            project_queries, self.query_mappings["project_queries"].items()
        ):
            response = await process_single_query(query, query_info)
            if query_info["key"] == "location" and response:
                results["project_info"].update(response)
            else:
                results["project_info"][query_info["key"]] = response

        dev_queries_info = list(self.query_mappings["development_queries"].items())
        for query, (_, query_info) in zip(development_queries, dev_queries_info):
            response = await process_single_query(query, query_info)
            results["development_info"][query_info["key"]] = response

        # Generate tags
        content = {
            "location": (
                f"{results['project_info'].get('location_name', '')} "
                f"{results['project_info'].get('location_notes', '')}"
            ),
            "technology": results["project_info"].get("technology_description", ""),
            "business_model": results["project_info"].get("business_model", ""),
            "feasibility": results["development_info"].get("feasibility_studies", ""),
            "environmental": results["development_info"].get("es_studies", ""),
            "permits": results["development_info"].get("permits", ""),
            "land": results["development_info"].get("land_status", ""),
            "ppa": results["development_info"].get("ppa_status", ""),
            "supplier": results["development_info"].get("supplier_status", ""),
            "grid": results["development_info"].get("grid_status", ""),
            "operator": results["development_info"].get("operator", ""),
            "epc": results["development_info"].get("epc", ""),
            "milestones": results["development_info"].get("other_milestones", ""),
        }
        formatted_content = "\n".join(
            f"{k}: {v}" for k, v in content.items() if v
        )
        tag_prompt = (
            "Based on the provided project information, generate 8-10 relevant tags for "
            "searching and filtering. Tags should be one word only except for multi-word "
            "technologies, locations, etc.\n"
            "Tags should cover: project type and stage, technology type and characteristics, "
            "geography and location specifics, scale/size indicators, key development status, "
            "environmental aspects, business model elements, infrastructure category.\n"
            "Return only the tags in a comma-separated format, no other text.\n"
            "Each tag should be highly specific to this project.\n"
            "Do not include generic tags like 'infrastructure' or 'project'."
        )
        tags_response = await self.call_openai_with_retry(formatted_content, tag_prompt)
        results["tags"] = (
            [t.strip() for t in tags_response.split(",")]
            if tags_response != "NA"
            else []
        )

        return results

    def get_queries_for_project_type(
        self, project_id: str, project_info: Dict
    ) -> Tuple[List[str], List[str]]:
        """
        Build query lists from query_mappings.json using project_info dict
        (replaces the Azure SQL lookup that was in the original).
        """
        country_code = project_info.get("country", "")
        stage_short = project_info.get("stage_summary", "")
        stage_detail = project_info.get("stage_detail", "")
        full_project_type = project_info.get("project_type", "")

        country_name = self.convert_country_code_to_name(country_code)

        stage_preface = self.query_mappings["stage_preface"].format(
            project_type=full_project_type,
            stage_short=stage_short,
            stage_detail=stage_detail,
        )

        project_queries = [
            query_info["query"].replace("{country_name}", country_name)
            if "{country_name}" in query_info["query"]
            else query_info["query"]
            for query_info in self.query_mappings["project_queries"].values()
        ]

        development_queries = [
            stage_preface + query_info["query"]
            for query_info in self.query_mappings["development_queries"].values()
            if not (
                query_info["key"] == "grid_status"
                and not full_project_type.startswith(("Energy", "Waste"))
            )
        ]

        return project_queries, development_queries

    # ── Utilities ─────────────────────────────────────────────────────────────

    def convert_country_code_to_name(self, country_code: str) -> str:
        with open("countries.json") as f:
            countries = json.load(f)
        return countries.get((country_code or "").upper(), "Unknown Country")

    def validate_and_clean_json(self, response: str) -> str:
        try:
            start = response.find("{")
            end = response.rfind("}")
            if start == -1 or end == -1:
                return "NA" if response.strip() == "NA" else "NA"
            json_str = response[start : end + 1]
            json.loads(json_str)
            return json_str
        except json.JSONDecodeError:
            return "NA"

    def clean_json_response(self, json_str: str) -> str:
        if json_str == "NA":
            return json_str
        try:
            data = json.loads(json_str)

            def clean_value(value: Any) -> Any:
                if isinstance(value, str):
                    return value.strip()
                if isinstance(value, list):
                    return [clean_value(i) for i in value]
                if isinstance(value, dict):
                    return {k: clean_value(v) for k, v in value.items()}
                return value

            return json.dumps(clean_value(data))
        except json.JSONDecodeError:
            return "NA"

    def is_valid_json_with_fields(
        self, json_str: str, expected_fields: List[str]
    ) -> bool:
        try:
            data = json.loads(json_str)
            return all(f in data for f in expected_fields)
        except json.JSONDecodeError:
            return False
