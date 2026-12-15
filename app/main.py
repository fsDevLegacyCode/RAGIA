from __future__ import annotations

import hashlib
import json
import os
import re
import csv
import sqlite3
import urllib.error
import urllib.request
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any
import unicodedata

import streamlit as st
import pandas as pd
import numpy as np
from openpyxl import load_workbook
from pypdf import PdfReader


ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
SEARCH_INDEX_PATH = ROOT / ".search_index.sqlite3"
OLLAMA_URL = os.getenv("OLLAMA_URL", "http://localhost:11434").rstrip("/")
DEFAULT_CHAT_MODEL = os.getenv("OLLAMA_CHAT_MODEL", "llama3.2")
DEFAULT_EMBED_MODEL = os.getenv("OLLAMA_EMBED_MODEL", "nomic-embed-text")
TOP_K = 1000
SEARCH_CANDIDATES = 10000
SEMANTIC_RERANK_LIMIT = 40
MAX_BATCH_RECORDS = 100
MAX_BATCH_CHARS = 20000
QUERY_STOPWORDS = {
    "com", "como", "das", "dos", "essa", "esse", "esta", "este", "mais", "me", "na", "nas",
    "no", "nos", "o", "os", "para", "pela", "pelo", "por", "qual", "quais", "que", "se", "sem",
    "sobre", "um", "uma", "umas", "uns", "voce", "voces", "de", "da", "do", "e", "em", "a", "as",
}


def ollama_post(endpoint: str, payload: dict[str, Any]) -> dict[str, Any]:
    request = urllib.request.Request(
        f"{OLLAMA_URL}{endpoint}",
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(request, timeout=180) as response:
            return json.loads(response.read().decode("utf-8"))
    except urllib.error.URLError as exc:
        raise RuntimeError(
            f"Não foi possível acessar o Ollama em {OLLAMA_URL}. "
            "Confirme que o Ollama está iniciado e tente novamente."
        ) from exc


def flatten_json_record(value: dict[str, Any], prefix: str = "") -> dict[str, Any]:
    flattened: dict[str, Any] = {}
    for key, item in value.items():
        name = f"{prefix}.{key}" if prefix else str(key)
        if isinstance(item, dict):
            flattened.update(flatten_json_record(item, name))
        elif isinstance(item, list):
            flattened[name] = json.dumps(item, ensure_ascii=False)
        else:
            flattened[name] = item
    return flattened


def make_dataset(
    name: str, table_name: str, records: list[dict[str, Any]] | pd.DataFrame
) -> dict[str, Any] | None:
    if isinstance(records, pd.DataFrame):
        if records.empty:
            return None
        frame = records
    else:
        if not records:
            return None
        frame = pd.DataFrame.from_records(records)
    frame.columns = [str(column).strip() or f"Coluna {index + 1}" for index, column in enumerate(frame.columns)]
    frame.dropna(how="all", inplace=True)
    frame.reset_index(drop=True, inplace=True)
    if frame.empty:
        return None
    columns = list(frame.columns)
    return {"name": name, "sheet": table_name, "columns": columns, "frame": frame}


def read_csv_frame(path: Path) -> pd.DataFrame:
    encoding = None
    sample = ""
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            with path.open("r", encoding=encoding, newline="") as csv_file:
                sample = csv_file.read(8192)
            break
        except UnicodeDecodeError:
            encoding = None
            continue
    if encoding is None:
        raise ValueError(f"Não foi possível identificar a codificação do CSV {path.name}.")
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    frame = pd.read_csv(path, sep=dialect.delimiter, encoding=encoding, low_memory=False)
    frame.columns = [str(column).strip() or f"Coluna {index + 1}" for index, column in enumerate(frame.columns)]
    return frame


def json_tables(path: Path) -> list[tuple[str, list[dict[str, Any]]]]:
    payload = json.loads(path.read_text(encoding="utf-8-sig"))
    if isinstance(payload, list):
        rows = [flatten_json_record(item) if isinstance(item, dict) else {"value": item} for item in payload]
        return [("Dados", rows)]
    if not isinstance(payload, dict):
        return [("Dados", [{"value": payload}])]

    tables: list[tuple[str, list[dict[str, Any]]]] = []
    list_fields = [(key, value) for key, value in payload.items() if isinstance(value, list)]
    if list_fields:
        for key, values in list_fields:
            rows = [flatten_json_record(item) if isinstance(item, dict) else {"value": item} for item in values]
            if rows:
                tables.append((str(key), rows))
        scalar_fields = {key: value for key, value in payload.items() if not isinstance(value, (list, dict))}
        if scalar_fields and tables:
            for _, rows in tables:
                for row in rows:
                    for key, value in scalar_fields.items():
                        row.setdefault(str(key), value)
        elif scalar_fields and not tables:
            tables.append(("Dados", [scalar_fields]))
        return tables
    return [("Dados", [flatten_json_record(payload)])]


def pdf_pages(path: Path) -> list[dict[str, Any]]:
    """Extract text from each PDF page as a searchable record."""
    reader = PdfReader(path)
    pages = []
    for page_number, page in enumerate(reader.pages, start=1):
        text = (page.extract_text() or "").strip()
        if text:
            pages.append({"Página": page_number, "Texto": text})
    if not pages:
        raise ValueError(
            f"Não foi possível extrair texto de {path.name}. "
            "PDFs digitalizados como imagem precisam de OCR antes de serem usados."
        )
    return pages


def read_data_files(progress: Any | None = None) -> list[dict[str, Any]]:
    datasets: list[dict[str, Any]] = []
    paths = sorted(
        path for path in DATA_DIR.iterdir()
        if path.is_file() and path.suffix.casefold() in {".xlsx", ".csv", ".json", ".pdf"}
    )
    total_files = len(paths)
    for file_number, path in enumerate(paths, start=1):
        if path.suffix.casefold() == ".xlsx":
            workbook = load_workbook(path, read_only=True, data_only=True)
            for sheet in workbook.worksheets:
                rows = sheet.iter_rows(values_only=True)
                headers = next(rows, None)
                if not headers:
                    continue
                clean_headers = [str(value).strip() if value is not None else f"Coluna {i + 1}" for i, value in enumerate(headers)]
                records: list[tuple[Any, ...]] = []
                for values in rows:
                    row = tuple(values[: len(clean_headers)])
                    if any(value is not None for value in row):
                        records.append(row)
                dataset = make_dataset(
                    path.name,
                    sheet.title,
                    pd.DataFrame.from_records(records, columns=clean_headers),
                )
                if dataset:
                    datasets.append(dataset)
            workbook.close()
        elif path.suffix.casefold() == ".csv":
            dataset = make_dataset(path.name, "Dados", read_csv_frame(path))
            if dataset:
                datasets.append(dataset)
        elif path.suffix.casefold() == ".json":
            for table_name, records in json_tables(path):
                dataset = make_dataset(path.name, table_name, records)
                if dataset:
                    datasets.append(dataset)
        else:
            dataset = make_dataset(path.name, "Páginas", pdf_pages(path))
            if dataset:
                datasets.append(dataset)
        if progress:
            progress(file_number, total_files, path.name)
    return datasets


def embed_texts(texts: list[str], model: str) -> list[list[float]]:
    # Ollama accepts a list of inputs and returns one vector per input.
    result = ollama_post("/api/embed", {"model": model, "input": texts})
    embeddings = result.get("embeddings")
    if not embeddings or len(embeddings) != len(texts):
        raise RuntimeError("O Ollama não retornou embeddings para todos os registros.")
    return embeddings


def dataset_signature(files: list[Path]) -> str:
    details = [(path.name, path.stat().st_size, path.stat().st_mtime_ns) for path in files]
    return hashlib.sha256(json.dumps(details, ensure_ascii=False).encode("utf-8")).hexdigest()


def cached_read_data_files(signature: str, progress: Any = None) -> list[dict[str, Any]]:
    """Keep loaded DataFrames in this Streamlit session between reruns."""
    cached = st.session_state.get("_loaded_data_cache")
    if cached and cached["signature"] == signature:
        return cached["datasets"]

    datasets = read_data_files(progress)
    st.session_state["_loaded_data_cache"] = {
        "signature": signature,
        "datasets": datasets,
    }
    return datasets


def prepare_search_index(
    datasets: list[dict[str, Any]], signature: str, progress: Any | None = None
) -> None:
    connection = sqlite3.connect(SEARCH_INDEX_PATH)
    try:
        connection.execute("PRAGMA journal_mode=WAL")
        connection.execute("PRAGMA synchronous=NORMAL")
        connection.execute("CREATE TABLE IF NOT EXISTS search_meta (key TEXT PRIMARY KEY, value TEXT NOT NULL)")
        connection.execute(
            "CREATE VIRTUAL TABLE IF NOT EXISTS search_docs USING "
            "fts5(source UNINDEXED, body, tokenize='unicode61 remove_diacritics 2')"
        )
        stored_signature = connection.execute(
            "SELECT value FROM search_meta WHERE key='dataset_signature'"
        ).fetchone()
        if stored_signature and stored_signature[0] == signature:
            return

        connection.execute("DELETE FROM search_docs")
        connection.execute("DELETE FROM search_meta")
        total_rows = sum(len(dataset["frame"]) for dataset in datasets)
        processed = 0
        batch: list[tuple[str, str]] = []
        for dataset in datasets:
            frame = dataset["frame"]
            columns = dataset["columns"]
            for start in range(0, len(frame), 2000):
                part = frame.iloc[start : start + 2000]
                bodies = pd.Series(
                    f"Arquivo: {dataset['name']}\nTabela: {dataset['sheet']}\n",
                    index=part.index,
                    dtype="string",
                )
                for column in columns:
                    values = part[column].astype("string").fillna("").str.strip()
                    bodies = bodies + column + ": " + values + "\n"
                batch.extend(
                    (
                        f"{dataset['name']} · {dataset['sheet']} · registro {offset}",
                        body,
                    )
                    for offset, body in enumerate(bodies.tolist(), start=start + 1)
                )
                processed += len(part)
                connection.executemany("INSERT INTO search_docs (source, body) VALUES (?, ?)", batch)
                batch.clear()
                if progress and total_rows:
                    progress(processed, total_rows)
        connection.execute(
            "INSERT OR REPLACE INTO search_meta (key, value) VALUES ('dataset_signature', ?)",
            (signature,),
        )
        connection.commit()
    finally:
        connection.close()


def retrieve(
    question: str,
    model: str,
    top_k: int = TOP_K,
    candidate_limit: int = SEARCH_CANDIDATES,
) -> list[dict[str, Any]]:
    terms = list(dict.fromkeys(re.findall(r"[\w]+", question.casefold(), flags=re.UNICODE)))
    content_terms = [term for term in terms if len(term) > 1 and term not in QUERY_STOPWORDS]
    terms = content_terms or [term for term in terms if len(term) > 1]
    if not terms:
        return []
    match_query = " OR ".join(f'"{term}"' for term in terms[:16])
    candidate_pool = (
        candidate_limit
        if top_k > SEMANTIC_RERANK_LIMIT
        else min(candidate_limit, max(40, top_k * 2))
    )
    connection = sqlite3.connect(SEARCH_INDEX_PATH)
    try:
        rows = connection.execute(
            "SELECT source, body FROM search_docs WHERE search_docs MATCH ? "
            "ORDER BY bm25(search_docs) LIMIT ?",
            (match_query, candidate_pool),
        ).fetchall()
    finally:
        connection.close()
    if not rows:
        return []

    candidates = [{"source": source, "text": body} for source, body in rows]
    if top_k > SEMANTIC_RERANK_LIMIT:
        return [{**item, "text": item["text"][:2000]} for item in candidates[:top_k]]

    try:
        vectors = np.asarray(
            embed_texts([question] + [item["text"][:2400] for item in candidates], model),
            dtype=np.float32,
        )
        norms = np.linalg.norm(vectors, axis=1, keepdims=True)
        vectors = vectors / np.maximum(norms, 1e-12)
        similarities = vectors[1:] @ vectors[0]
        selected = np.argsort(similarities)[::-1][:top_k]
        context_chars_per_record = max(400, 18000 // max(len(selected), 1))
        result = []
        for index in selected:
            item = candidates[int(index)]
            result.append({**item, "text": item["text"][:context_chars_per_record]})
        return result
    except Exception:
        # Keep search available if the embedding model is missing; FTS results
        # are already ranked by lexical relevance.
        context_chars_per_record = max(400, 18000 // max(min(top_k, len(candidates)), 1))
        return [
            {**item, "text": item["text"][:context_chars_per_record]}
            for item in candidates[:top_k]
        ]


def split_context_batches(context: list[dict[str, Any]]) -> list[list[dict[str, Any]]]:
    batches: list[list[dict[str, Any]]] = []
    current: list[dict[str, Any]] = []
    current_chars = 0
    for item in context:
        item_chars = len(item["text"]) + len(item["source"])
        if current and (
            len(current) >= MAX_BATCH_RECORDS
            or current_chars + item_chars > MAX_BATCH_CHARS
        ):
            batches.append(current)
            current = []
            current_chars = 0
        current.append(item)
        current_chars += item_chars
    if current:
        batches.append(current)
    return batches


def summarize_context_batch(
    question: str,
    context: list[dict[str, Any]],
    chat_model: str,
    batch_number: int,
    combining_summaries: bool = False,
) -> str:
    excerpts = "\n\n---\n\n".join(
        f"Fonte: {item['source']}\n{item['text']}" for item in context
    )
    if combining_summaries:
        system_prompt = (
            "Combine os resumos fornecidos para responder à pergunta. Retorne até 4 achados curtos, "
            "preserve os dados e fontes que se repetem ou são importantes, e não invente estatísticas. "
            "Esses textos são sínteses de lotes, não linhas brutas da base."
        )
        user_content = f"Pergunta: {question}\nResumos intermediários {batch_number}:\n{excerpts}"
    else:
        system_prompt = (
            "Analise este lote de registros para responder à pergunta. "
            "Retorne apenas fatos relevantes, padrões e exemplos concretos, em até 4 tópicos curtos. "
            "Não extrapole para a base inteira nem invente totais globais. "
            "Preserve os IDs e as fontes que sustentam os achados."
        )
        user_content = (
            f"Pergunta: {question}\nLote {batch_number}, com {len(context)} registros:\n"
            f"{excerpts}"
        )
    response = ollama_post(
        "/api/chat",
        {
            "model": chat_model,
            "stream": False,
            "keep_alive": "10m",
            "options": {"temperature": 0.1, "num_predict": 160, "num_ctx": 8192},
            "messages": [
                {
                    "role": "system",
                    "content": system_prompt,
                },
                {"role": "user", "content": user_content},
            ],
        },
    )
    return response.get("message", {}).get("content", "Sem achados neste lote.")


def answer_question_stream(
    question: str,
    context: list[dict[str, Any]],
    chat_model: str,
    full_dataset: bool = False,
):
    excerpts = "\n\n---\n\n".join(
        f"Fonte: {item['source']}\n{item['text']}" for item in context
    )
    if full_dataset:
        system_prompt = (
            "Escreva um relatório em português com base exclusivamente no perfil estatístico calculado pelo Pandas "
            "sobre todos os registros da base. Os números e distribuições informados são cálculos da base completa. "
            "Destaque todos os tipos/categorias listados quando a pergunta pedir todos. Não invente valores nem "
            "calcule métricas que não estejam no perfil. Separe fatos, padrões e limitações. Cite o arquivo e as colunas."
        )
    else:
        system_prompt = (
            "Você responde perguntas sobre os arquivos de dados fornecidos. Use somente os dados do contexto. "
            "Se não houver dados suficientes, diga isso claramente. Os dados de contexto podem ser uma amostra; "
            "não apresente contagens ou totais da base inteira a menos que estejam calculados explicitamente. "
            "Responda em português, de forma direta, e cite as fontes relevantes."
        )
    request = urllib.request.Request(
        f"{OLLAMA_URL}/api/chat",
        data=json.dumps(
            {
                "model": chat_model,
                "stream": True,
                "keep_alive": "10m",
                "options": {"temperature": 0.2, "num_predict": 512, "num_ctx": 8192},
                "messages": [
                    {
                        "role": "system",
                        "content": system_prompt,
                    },
                    {"role": "user", "content": f"Contexto recuperado:\n{excerpts}\n\nPergunta: {question}"},
                ],
            }
        ).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(request, timeout=180) as response:
            for line in response:
                if not line.strip():
                    continue
                event = json.loads(line.decode("utf-8"))
                if event.get("error"):
                    raise RuntimeError(event["error"])
                content = event.get("message", {}).get("content", "")
                if content:
                    yield content
    except urllib.error.URLError as exc:
        raise RuntimeError(
            f"Não foi possível acessar o Ollama em {OLLAMA_URL}. "
            "Confirme que o Ollama está iniciado e tente novamente."
        ) from exc


def plan_aggregation(question: str, datasets: list[dict[str, Any]], chat_model: str) -> dict[str, Any] | None:
    schema = [
        {"dataset": f"{item['name']} / {item['sheet']}", "columns": item["columns"]}
        for item in datasets
    ]
    response = ollama_post(
        "/api/chat",
        {
            "model": chat_model,
            "stream": False,
            "keep_alive": "10m",
            "options": {"temperature": 0, "num_predict": 256},
            "format": "json",
            "messages": [
                {
                    "role": "system",
                    "content": (
                        "Interprete se a pergunta requer cálculo exato sobre uma planilha inteira. "
                        "Se for busca ou pergunta descritiva sem agregação, responda com operation=none. "
                        "Escolha apenas uma tabela e nomes de colunas exatamente como aparecem no esquema. "
                        "Retorne JSON com dataset, operation (sum, average, count, min, max, count_distinct, "
                        "group_sum, group_average ou group_count), column, group_by e filters. "
                        "filters é uma lista de objetos column, operator (eq, contains, gt, gte, lt, lte) e value. "
                        "Para count, column pode ser null; para operações agrupadas, informe group_by. "
                        "Para nenhuma agregação use {\"operation\":\"none\"}."
                    ),
                },
                {
                    "role": "user",
                    "content": f"Esquema disponível: {json.dumps(schema, ensure_ascii=False)}\nPergunta: {question}",
                },
            ],
        },
    )
    try:
        plan = json.loads(response.get("message", {}).get("content", "{}"))
    except json.JSONDecodeError:
        return None
    if not isinstance(plan, dict):
        return None
    if plan.get("operation") == "none":
        return None
    dataset_key = plan.get("dataset")
    dataset = next(
        (item for item in datasets if dataset_key in (item["name"], item["sheet"], f"{item['name']} / {item['sheet']}") ),
        None,
    )
    allowed_ops = {"sum", "average", "count", "min", "max", "count_distinct", "group_sum", "group_average", "group_count"}
    if dataset is None or plan.get("operation") not in allowed_ops:
        return None
    if plan.get("column") is not None and plan["column"] not in dataset["columns"]:
        return None
    if plan.get("group_by") is not None and plan["group_by"] not in dataset["columns"]:
        return None
    if plan["operation"].startswith("group_") and plan.get("group_by") is None:
        return None
    if plan["operation"] in {"sum", "average", "min", "max", "count_distinct", "group_sum", "group_average"} and plan.get("column") is None:
        return None
    filters = plan.get("filters", [])
    if not isinstance(filters, list):
        return None
    for condition in filters:
        if not isinstance(condition, dict):
            return None
        if condition.get("column") not in dataset["columns"]:
            return None
        if condition.get("operator") not in {"eq", "contains", "gt", "gte", "lt", "lte"}:
            return None
    plan["_dataset"] = dataset
    return plan


def numeric_value(value: Any) -> Decimal | None:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        number = Decimal(str(value))
        return number if number.is_finite() else None
    if isinstance(value, str):
        cleaned = re.sub(r"[^\d,.-]", "", value.strip())
        if "," in cleaned and "." in cleaned:
            cleaned = cleaned.replace(",", "") if cleaned.rfind(".") > cleaned.rfind(",") else cleaned.replace(".", "").replace(",", ".")
        elif "," in cleaned:
            tail = cleaned.rsplit(",", 1)[-1]
            cleaned = cleaned.replace(",", ".") if len(tail) in (1, 2) else cleaned.replace(",", "")
        try:
            number = Decimal(cleaned)
            return number if number.is_finite() else None
        except InvalidOperation:
            return None
    return None


def numeric_series(series: pd.Series) -> pd.Series:
    """Convert numeric columns, including common US and European CSV formats."""
    if pd.api.types.is_numeric_dtype(series.dtype):
        return pd.to_numeric(series, errors="coerce")

    text = series.astype("string").str.strip().str.replace(r"[^\d,.-]", "", regex=True)
    both_separators = text.str.contains(",", na=False) & text.str.contains(r"\.", na=False)
    comma_is_decimal = both_separators & (text.str.rfind(",") > text.str.rfind("."))
    text.loc[both_separators & ~comma_is_decimal] = text.loc[both_separators & ~comma_is_decimal].str.replace(",", "", regex=False)
    text.loc[comma_is_decimal] = (
        text.loc[comma_is_decimal].str.replace(".", "", regex=False).str.replace(",", ".", regex=False)
    )

    comma_only = text.str.contains(",", na=False) & ~text.str.contains(r"\.", na=False)
    decimal_comma = text.str.extract(r",(\d+)$", expand=False).str.len().isin([1, 2])
    use_decimal_comma = comma_only & decimal_comma
    text.loc[use_decimal_comma] = text.loc[use_decimal_comma].str.replace(",", ".", regex=False)
    text.loc[comma_only & ~decimal_comma] = text.loc[comma_only & ~decimal_comma].str.replace(",", "", regex=False)
    return pd.to_numeric(text, errors="coerce")


def calculate_aggregation(plan: dict[str, Any]) -> tuple[str, int]:
    dataset = plan["_dataset"]
    operation = plan["operation"]
    frame = dataset["frame"]
    mask = pd.Series(True, index=frame.index)
    for condition in plan.get("filters", []):
        column = condition["column"]
        operator = condition["operator"]
        expected = condition.get("value")
        series = frame[column]
        if operator == "eq":
            mask &= series.astype("string").str.lower().eq(str(expected).casefold()).fillna(False)
        elif operator == "contains":
            mask &= series.astype("string").str.contains(str(expected), case=False, regex=False, na=False)
        else:
            numeric = numeric_series(series)
            threshold = numeric_value(expected)
            if threshold is None:
                raise ValueError(f"O filtro numérico para **{column}** não é válido.")
            threshold = float(threshold)
            if operator == "gt":
                mask &= numeric.gt(threshold)
            elif operator == "gte":
                mask &= numeric.ge(threshold)
            elif operator == "lt":
                mask &= numeric.lt(threshold)
            else:
                mask &= numeric.le(threshold)
    filtered = frame.loc[mask]
    row_count = len(filtered)
    column = plan.get("column")

    if operation.startswith("group_"):
        group_by = plan.get("group_by")
        if group_by not in dataset["columns"]:
            raise ValueError("A coluna de agrupamento não foi identificada com segurança.")
        group_keys = filtered[group_by].astype("string").fillna("(vazio)")
        if operation == "group_count":
            grouped = filtered.groupby(group_keys, dropna=False, sort=False).size()
        else:
            if column not in dataset["columns"]:
                raise ValueError("A coluna para calcular não foi identificada com segurança.")
            numbers = numeric_series(filtered[column])
            values = pd.DataFrame({"group": group_keys, "value": numbers}, index=filtered.index).dropna(subset=["value"])
            grouped = values.groupby("group", dropna=False, sort=False)["value"]
            grouped = grouped.sum() if operation == "group_sum" else grouped.mean()
        output = []
        for key, result in grouped.sort_index(key=lambda values: values.astype("string").str.casefold()).items():
            output.append(f"- **{key}:** {format_number(result)}")
        result_text = "\n".join(output) or "Nenhum registro corresponde aos filtros."
        return (
            f"Cálculo exato em **{dataset['name']} · {dataset['sheet']}** "
            f"({row_count} linhas consideradas):\n\n{result_text}",
            row_count,
        )

    if operation == "count":
        result = int(filtered[column].count()) if column else row_count
    elif operation == "count_distinct":
        result = int(filtered[column].nunique(dropna=True))
    else:
        if column not in dataset["columns"]:
            raise ValueError("A coluna para calcular não foi identificada com segurança.")
        numbers = numeric_series(filtered[column]).dropna()
        if numbers.empty:
            return (f"Não encontrei valores numéricos em **{column}** após aplicar os filtros.", row_count)
        if operation == "sum":
            result = numbers.sum()
        elif operation == "average":
            result = numbers.mean()
        elif operation == "min":
            result = numbers.min()
        else:
            result = numbers.max()
    label = column or "registros"
    return (
        f"Cálculo exato de **{label}** em **{dataset['name']} · {dataset['sheet']}**: "
        f"**{format_number(result)}** ({row_count} linhas consideradas).",
        row_count,
    )


def format_number(value: Decimal | float | int) -> str:
    if isinstance(value, int) or (isinstance(value, Decimal) and value == value.to_integral_value()) or (isinstance(value, float) and value.is_integer()):
        return f"{int(value):,}".replace(",", ".")
    return f"{value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def looks_like_aggregation(question: str) -> bool:
    normalized = unicodedata.normalize("NFKD", question.casefold())
    normalized = "".join(char for char in normalized if not unicodedata.combining(char))
    terms = r"\b(total|soma|somar|media|average|sum|quantos|quantas|contagem|contar|minimo|maximo|maior|menor|agrup\w*)\b"
    return re.search(terms, normalized) is not None or bool(
        re.search(r"\bpor\s+(categoria|plano|cidade|status|local|pais|canal|agente)\b", normalized)
    )


def normalized_text(value: str) -> str:
    normalized = unicodedata.normalize("NFKD", value.casefold())
    return "".join(char for char in normalized if not unicodedata.combining(char))


def looks_like_report(question: str) -> bool:
    normalized = normalized_text(question)
    return bool(
        re.search(
            r"\b(relatorios?|reports?|panoramas?|visao geral|resumos? gerais?|analises? gerais?|analises? completas?)\b",
            normalized,
        )
    )


def build_full_data_report_context(
    question: str, datasets: list[dict[str, Any]], max_chars: int = 20000
) -> tuple[dict[str, str], int]:
    question_text = normalized_text(question)
    crime_focus = any(term in question_text for term in ("crime", "criminal", "crim", "tipo de crime"))
    report_lines: list[str] = [
        "ESTATÍSTICAS CALCULADAS COM PANDAS SOBRE TODOS OS REGISTROS DAS TABELAS ABAIXO.",
        "As contagens e distribuições incluídas são cálculos da base completa, não uma amostra.",
    ]
    total_rows = 0

    for dataset in datasets:
        frame = dataset["frame"]
        total_rows += len(frame)
        report_lines.append(
            f"\n## {dataset['name']} · {dataset['sheet']}\n"
            f"Registros: {len(frame):,}. Colunas: {len(frame.columns)}.".replace(",", ".")
        )
        missing = frame.isna().sum()
        missing = missing[missing > 0].sort_values(ascending=False).head(8)
        if not missing.empty:
            report_lines.append(
                "Campos com mais dados ausentes: "
                + "; ".join(f"{column}: {int(count):,}".replace(",", ".") for column, count in missing.items())
            )

        date_columns = [column for column in frame.columns if "date" in normalized_text(str(column)) or "data" in normalized_text(str(column))]
        for column in date_columns[:2]:
            parsed = pd.to_datetime(frame[column], errors="coerce", format="mixed")
            parsed = parsed.dropna()
            if not parsed.empty:
                report_lines.append(f"Período em {column}: {parsed.min()} a {parsed.max()}.")
                yearly_counts = parsed.dt.year.value_counts().sort_index()
                if 1 < len(yearly_counts) <= 30:
                    report_lines.append(
                        f"Registros por ano em {column}: "
                        + "; ".join(f"{int(year)}: {int(count):,}".replace(",", ".") for year, count in yearly_counts.items())
                    )

        numeric_columns = [
            column for column in frame.columns
            if pd.api.types.is_numeric_dtype(frame[column].dtype)
            and not any(
                term in normalized_text(str(column))
                for term in ("id", "code", "codigo", "lat", "lon", "long", " cd", "part", "time", "dist", " no")
            )
        ]
        if numeric_columns:
            numeric_stats = []
            for column in numeric_columns[:8]:
                values = numeric_series(frame[column]).dropna()
                if values.empty:
                    continue
                numeric_stats.append(
                    f"{column}: mín {format_number(values.min())}, média {format_number(values.mean())}, "
                    f"máx {format_number(values.max())} (n={len(values):,})".replace(",", ".")
                )
            if numeric_stats:
                report_lines.append("Resumo numérico: " + "; ".join(numeric_stats))

        categorical_columns = [
            column for column in frame.columns
            if not pd.api.types.is_numeric_dtype(frame[column].dtype)
        ]
        prioritized = []
        for column in categorical_columns:
            name = normalized_text(str(column))
            if crime_focus:
                if any(term in name for term in ("crime", "crim", "crm", "offense", "offence", "tipo", "type", "category", "categoria")):
                    prioritized.append(column)
            elif any(term in name for term in ("type", "tipo", "category", "categoria", "status", "desc", "area", "canal", "plano")):
                prioritized.append(column)
        if not prioritized:
            prioritized = categorical_columns[:8]

        for column in prioritized[:10]:
            counts = frame[column].value_counts(dropna=False)
            if counts.empty:
                continue
            include_all = crime_focus and len(counts) <= 300
            selected = counts if include_all else counts.head(20)
            heading = f"Distribuição completa de {column}" if include_all else f"Valores mais frequentes em {column}"
            denominator = max(len(frame), 1)
            categories = "; ".join(
                f"{('(vazio)' if pd.isna(value) else str(value))}: {int(count):,} "
                f"({100 * int(count) / denominator:.1f}%)".replace(",", ".")
                for value, count in selected.items()
            )
            report_lines.append(
                f"{heading} (valores distintos: {len(counts):,}): {categories}".replace(",", ".")
            )

    profile = "\n".join(report_lines)
    if len(profile) > max_chars:
        profile = profile[:max_chars] + "\n[Resumo abreviado para caber no contexto do modelo.]"
    return {"source": "Perfil Pandas da base completa", "text": profile}, total_rows


def build_report_charts(
    datasets: list[dict[str, Any]], question: str, max_charts_per_dataset: int = 6
) -> list[dict[str, Any]]:
    question_text = normalized_text(question)
    crime_focus = any(term in question_text for term in ("crime", "criminal", "crim"))
    charts: list[dict[str, Any]] = []

    for dataset in datasets:
        frame = dataset["frame"]
        source = f"{dataset['name']} · {dataset['sheet']}"
        dataset_charts: list[dict[str, Any]] = []
        normalized_columns = {column: normalized_text(str(column)) for column in frame.columns}

        date_columns = [
            column for column, name in normalized_columns.items()
            if "date" in name or "data" in name
        ]
        date_columns.sort(
            key=lambda column: 0 if any(term in normalized_columns[column] for term in ("occ", "created", "transaction")) else 1
        )
        for column in date_columns:
            parsed = pd.to_datetime(frame[column], errors="coerce", format="mixed").dropna()
            if parsed.empty:
                continue
            counts = parsed.dt.to_period("M").astype(str).value_counts().sort_index().tail(60)
            if len(counts) > 1:
                dataset_charts.append(
                    {
                        "kind": "line",
                        "title": f"Registros ao longo do tempo · {column}",
                        "source": source,
                        "data": pd.DataFrame({"Período": counts.index, "Registros": counts.values}),
                        "x": "Período",
                        "y": "Registros",
                    }
                )
            break

        category_columns = [
            column for column in frame.columns
            if not pd.api.types.is_numeric_dtype(frame[column].dtype)
            and not any(term in normalized_columns[column] for term in ("id", "location", "cross street", "mocode"))
        ]

        def category_priority(column: str) -> tuple[int, str]:
            name = normalized_columns[column]
            if crime_focus:
                priority_terms = ("crm", "crime", "offense", "offence", "type", "tipo", "vict sex", "area name", "status", "weapon", "premis")
            else:
                priority_terms = ("type", "tipo", "category", "categoria", "status", "area", "desc", "sex", "channel", "plan")
            for rank, term in enumerate(priority_terms):
                if term in name:
                    return rank, name
            return len(priority_terms), name

        for column in sorted(category_columns, key=category_priority):
            if len(dataset_charts) >= max_charts_per_dataset - 2:
                break
            distinct = int(frame[column].nunique(dropna=True))
            if distinct < 2 or distinct > 1000:
                continue
            counts = frame[column].astype("string").fillna("(vazio)").value_counts().head(15)
            if counts.empty:
                continue
            dataset_charts.append(
                {
                    "kind": "bar",
                    "title": f"Mais frequentes · {column}",
                    "source": source,
                    "data": pd.DataFrame({"Categoria": counts.index.astype(str), "Registros": counts.values}),
                    "x": "Categoria",
                    "y": "Registros",
                }
            )

        numeric_columns = [
            column for column in frame.columns
            if pd.api.types.is_numeric_dtype(frame[column].dtype)
            and not any(term in normalized_columns[column] for term in ("id", "code", "codigo", " cd", "part", "time", "dist", " lat", " lon", "long"))
        ]
        for column in numeric_columns:
            if len(dataset_charts) >= max_charts_per_dataset - 1:
                break
            values = pd.to_numeric(frame[column], errors="coerce").dropna()
            values = values[np.isfinite(values)]
            if values.nunique() < 10:
                continue
            bins = pd.cut(values, bins=20, duplicates="drop").value_counts(sort=False)
            bins.index = bins.index.astype(str)
            dataset_charts.append(
                {
                    "kind": "bar",
                    "title": f"Distribuição de {column}",
                    "source": source,
                    "data": pd.DataFrame({"Faixa": bins.index, "Registros": bins.values}),
                    "x": "Faixa",
                    "y": "Registros",
                }
            )

        latitude = next((column for column, name in normalized_columns.items() if name in {"lat", "latitude"}), None)
        longitude = next((column for column, name in normalized_columns.items() if name in {"lon", "lng", "long", "longitude"}), None)
        if latitude and longitude and len(dataset_charts) < max_charts_per_dataset:
            points = frame[[latitude, longitude]].rename(columns={latitude: "latitude", longitude: "longitude"})
            points["latitude"] = pd.to_numeric(points["latitude"], errors="coerce")
            points["longitude"] = pd.to_numeric(points["longitude"], errors="coerce")
            points = points.dropna().sample(n=min(3000, len(points.dropna())), random_state=7)
            if not points.empty:
                dataset_charts.append(
                    {
                        "kind": "map",
                        "title": "Distribuição geográfica dos registros (amostra de até 3.000 pontos)",
                        "source": source,
                        "data": points,
                    }
                )

        charts.extend(dataset_charts[:max_charts_per_dataset])
    return charts


def render_report_charts(charts: list[dict[str, Any]]) -> None:
    if not charts:
        st.info("Não encontrei colunas adequadas para criar gráficos neste relatório.")
        return
    st.markdown("#### Gráficos dos dados")
    chart_columns = st.columns(2)
    for position, chart in enumerate(charts):
        with chart_columns[position % 2]:
            st.markdown(f"**{chart['title']}**")
            st.caption(chart["source"])
            try:
                if chart["kind"] == "line":
                    st.line_chart(chart["data"], x=chart["x"], y=chart["y"], height=300)
                elif chart["kind"] == "map":
                    st.map(chart["data"], height=340)
                else:
                    st.bar_chart(chart["data"], x=chart["x"], y=chart["y"], height=300)
            except Exception as exc:
                st.warning(f"Não consegui desenhar o gráfico {chart['title']}: {exc}")


st.set_page_config(page_title="RAG com Ollama", page_icon="📚", layout="wide")
st.markdown(
    """
    <style>
    :root { --ink: #18231f; --muted: #718078; --green: #276b4c; --mint: #e8f3ec; }
    .stApp { background: #f5f7f4; color: var(--ink); font-family: 'Aptos', 'Segoe UI', sans-serif; }
    [data-testid="stHeader"] { background: transparent; }
    .block-container { max-width: 1180px; padding-top: 2.5rem; padding-bottom: 4rem; }
    h1, h2, h3 { font-family: 'Aptos Display', 'Segoe UI', sans-serif !important; letter-spacing: -0.035em; color: var(--ink); }
    .hero { background: linear-gradient(120deg, #163e2d 0%, #276b4c 68%, #418160 100%); color: white; border-radius: 24px; padding: 2rem 2.25rem; margin: .4rem 0 1.35rem; box-shadow: 0 14px 34px #173d2c1a; }
    .hero-kicker { color: #c3e3cf; text-transform: uppercase; letter-spacing: .14em; font-size: .72rem; font-weight: 700; }
    .hero h1 { color: white !important; font-size: clamp(2rem, 4vw, 3.1rem); line-height: 1.12; margin: .5rem 0; }
    .hero p { color: #e0eee5; max-width: 650px; margin: 0; font-size: 1.03rem; }
    .metric-card { background: white; border: 1px solid #e4eae5; border-radius: 16px; padding: 1rem 1.15rem; min-height: 92px; }
    .metric-label { color: var(--muted); font-size: .78rem; font-weight: 600; }
    .metric-value { color: var(--ink); font-family: 'Aptos Display', 'Segoe UI', sans-serif; font-size: 1.45rem; font-weight: 800; margin-top: .2rem; }
    [data-testid="stSidebar"] { background: #eef2ed; border-right: 1px solid #e1e8e2; }
    [data-testid="stChatMessage"] { background: white; border: 1px solid #e5ebe6; border-radius: 18px; padding: 1rem 1.1rem; }
    [data-testid="stChatInput"] { border-radius: 16px; }
    div.stButton > button { border-radius: 10px; font-weight: 600; }
    </style>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.header("Configuração")
    ollama_url = st.text_input("URL do Ollama", value=OLLAMA_URL)
    if ollama_url.rstrip("/") != OLLAMA_URL:
        OLLAMA_URL = ollama_url.rstrip("/")
    chat_model = st.text_input("Modelo de conversa", value=DEFAULT_CHAT_MODEL)
    embed_model = st.text_input("Modelo de embeddings", value=DEFAULT_EMBED_MODEL)
    context_count = st.slider(
        "Registros enviados ao modelo",
        min_value=5,
        max_value=10000,
        value=TOP_K,
        step=5,
        help="Acima de 40 registros, o app divide a amostra em lotes; 10.000 pode exigir muitas chamadas. Relatórios gerais usam Pandas na base inteira.",
    )
    st.caption("Instale os modelos no Ollama antes de usar (por exemplo: `ollama pull llama3.2` e `ollama pull nomic-embed-text`).")

SUPPORTED_EXTENSIONS = {".xlsx", ".csv", ".json", ".pdf"}
files = sorted(
    (
        path for path in DATA_DIR.iterdir()
        if path.is_file() and path.suffix.casefold() in SUPPORTED_EXTENSIONS
    ),
    key=lambda path: path.name.casefold(),
) if DATA_DIR.exists() else []

st.markdown(
    "<section class='hero'><div class='hero-kicker'>Workspace de dados · Ollama local</div>"
    "<h1>Converse com seus dados.</h1>"
    "<p>Encontre respostas nos seus arquivos e calcule métricas sobre o conjunto completo de registros.</p></section>",
    unsafe_allow_html=True,
)
data_error = None
datasets: list[dict[str, Any]] = []
signature = dataset_signature(files)
with st.status("Lendo arquivos e preparando os dados…", expanded=True) as read_status:
    read_progress = st.progress(0.0)
    read_detail = st.empty()
    try:
        datasets = cached_read_data_files(
            signature,
            progress=lambda done, total, filename: (
                read_progress.progress(0.45 * done / total),
                read_detail.caption(f"Lendo {filename} ({done} de {total})"),
            )
        )
        read_progress.progress(0.45)
        read_detail.caption("Dados carregados. Preparando o índice textual…")
        if not files:
            read_progress.progress(1.0)
            read_detail.caption("Nenhum arquivo compatível encontrado.")
        else:
            prepare_search_index(
                datasets,
                signature,
                progress=lambda done, total: (
                    read_progress.progress(0.45 + 0.55 * done / total),
                    read_detail.caption(f"Indexando registros para busca ({done:,} de {total:,})".replace(",", ".")),
                ),
            )
            read_progress.progress(1.0)
        read_status.update(label=f"Leitura concluída: {len(files)} arquivos", state="complete", expanded=False)
    except Exception as exc:
        data_error = str(exc)
        read_status.update(label="Erro ao ler os arquivos", state="error", expanded=True)

total_rows = sum(len(item["frame"]) for item in datasets)
metric_cols = st.columns(3)
for col, label, value in zip(metric_cols, ["Arquivos", "Registros disponíveis", "Busca indexada"], [len(files), f"{total_rows:,}".replace(",", "."), "Pronta"]):
    col.markdown(f"<div class='metric-card'><div class='metric-label'>{label}</div><div class='metric-value'>{value}</div></div>", unsafe_allow_html=True)
st.write("")
if data_error:
    st.warning(f"Não consegui ler os arquivos em `data`: {data_error}")
elif not files:
    st.info(f"Adicione arquivos `.xlsx`, `.csv`, `.json` ou `.pdf` à pasta `{DATA_DIR}` para começar.")
else:
    st.caption("A amostra é ordenada por relevância textual à pergunta; até 40 registros também passam por reranking com embeddings.")

if "messages" not in st.session_state:
    st.session_state.messages = []
for message in st.session_state.messages:
    with st.chat_message(message["role"]):
        st.markdown(message["content"])
        if message.get("charts"):
            render_report_charts(message["charts"])

if question := st.chat_input("Ex.: Quais produtos estão com estoque baixo?"):
    st.session_state.messages.append({"role": "user", "content": question})
    with st.chat_message("user"):
        st.markdown(question)
    with st.chat_message("assistant"):
        with st.spinner("Analisando os dados e preparando a resposta…"):
            try:
                if data_error:
                    raise RuntimeError(f"Não foi possível ler os arquivos em `data`: {data_error}")
                if not datasets:
                    raise RuntimeError(f"Adicione arquivos `.xlsx`, `.csv`, `.json` ou `.pdf` à pasta `{DATA_DIR}`.")
                passages = []
                report_charts = []
                streamed = False
                if looks_like_report(question):
                    report_context, report_rows = build_full_data_report_context(question, datasets)
                    report_charts = build_report_charts(datasets, question)
                    st.caption(
                        f"Perfil calculado com Pandas sobre {report_rows:,} registros da base completa.".replace(",", ".")
                    )
                    answer = st.write_stream(
                        answer_question_stream(
                            question,
                            [report_context],
                            chat_model,
                            full_dataset=True,
                        )
                    )
                    render_report_charts(report_charts)
                    streamed = True
                elif looks_like_aggregation(question):
                    plan = plan_aggregation(question, datasets, chat_model)
                    if plan:
                        answer, rows_count = calculate_aggregation(plan)
                        st.caption(f"Cálculo feito em {rows_count:,} linhas da tabela selecionada.".replace(",", "."))
                    else:
                        answer = (
                            "Não consegui mapear esse cálculo com segurança para uma tabela e coluna. "
                            "Tente indicar a métrica e, se necessário, o filtro ou agrupamento."
                        )
                else:
                    passages = retrieve(question, embed_model, top_k=context_count)
                    st.caption(f"Análise baseada em {len(passages)} registros recuperados.")
                    if len(passages) > SEMANTIC_RERANK_LIMIT:
                        batches = split_context_batches(passages)
                        summaries = []
                        with st.status(
                            f"Analisando {len(passages)} registros em {len(batches)} lotes…",
                            expanded=True,
                        ) as batch_status:
                            batch_progress = st.progress(0.0)
                            for batch_number, batch in enumerate(batches, start=1):
                                summary = summarize_context_batch(
                                    question,
                                    batch,
                                    chat_model,
                                    batch_number,
                                )
                                first_source = batch[0]["source"]
                                last_source = batch[-1]["source"]
                                summaries.append(
                                    {
                                        "source": f"Síntese dos lotes {batch_number} · {first_source} a {last_source}",
                                        "text": summary,
                                    }
                                )
                                batch_progress.progress(batch_number / len(batches))
                                batch_status.update(
                                    label=f"Lotes analisados: {batch_number} de {len(batches)}",
                                    state="running",
                                )
                            synthesis_round = 1
                            while len(summaries) > 20:
                                summary_batches = split_context_batches(summaries)
                                reduced = []
                                for batch_number, batch in enumerate(summary_batches, start=1):
                                    summary = summarize_context_batch(
                                        question,
                                        batch,
                                        chat_model,
                                        batch_number,
                                        combining_summaries=True,
                                    )
                                    reduced.append(
                                        {
                                            "source": f"Síntese nível {synthesis_round}, lote {batch_number}",
                                            "text": summary,
                                        }
                                    )
                                    batch_status.update(
                                        label=(
                                            f"Combinando sínteses · nível {synthesis_round}, "
                                            f"lote {batch_number} de {len(summary_batches)}"
                                        ),
                                        state="running",
                                    )
                                summaries = reduced
                                synthesis_round += 1
                            batch_status.update(
                                label="Combinando os achados dos lotes…",
                                state="complete",
                                expanded=False,
                            )
                        answer = st.write_stream(
                            answer_question_stream(question, summaries, chat_model)
                        )
                    else:
                        answer = st.write_stream(answer_question_stream(question, passages, chat_model))
                    streamed = True
                if not streamed:
                    st.markdown(answer)
                if passages:
                    with st.expander("Registros usados como contexto"):
                        for item in passages[:20]:
                            st.markdown(f"**{item['source']}**")
                            st.code(item["text"], language="text")
                        if len(passages) > 20:
                            st.caption(f"Exibindo os 20 primeiros de {len(passages)} registros analisados.")
                assistant_message = {"role": "assistant", "content": answer}
                if report_charts:
                    assistant_message["charts"] = report_charts
                st.session_state.messages.append(assistant_message)
            except Exception as exc:
                answer = f"Não consegui responder agora: {exc}"
                st.error(answer)
                st.session_state.messages.append({"role": "assistant", "content": answer})
