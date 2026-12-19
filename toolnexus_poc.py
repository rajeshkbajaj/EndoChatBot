import asyncio
import json
import threading
from typing import Any, Callable

import requests

from retrieval_index import retrieve_chunks


def run_document_search_poc(
    question: str,
    corpus_id: str,
    *,
    model: str,
    base_url: str,
    endpoint: str,
    api_token: str,
    refresh_token: str,
    subscription_key: str,
    refresh_url: str,
    timeout_seconds: int = 90,
    post: Callable[..., Any] | None = None,
) -> tuple[str, str, str]:
    if not corpus_id:
        raise ValueError("Load and index documents before using the Toolnexus POC.")
    if not question or not question.strip():
        raise ValueError("Enter a question before using the Toolnexus POC.")

    from toolnexus import create_in_process_client, create_toolkit, define_tool

    post = post or requests.post
    tokens = {"api_token": api_token, "refresh_token": refresh_token}
    token_lock = threading.Lock()
    api_url = base_url.rstrip("/") + "/" + endpoint.lstrip("/")

    def request_headers():
        return {
            "subscription-key": subscription_key,
            "api-token": tokens["api_token"],
            "api-version": "3.0",
        }

    def refresh_tokens():
        response = post(
            refresh_url,
            headers={
                "api-token": tokens["api_token"],
                "refresh-token": tokens["refresh_token"],
                "subscription-key": subscription_key,
                "api-version": "3.0",
            },
            timeout=timeout_seconds,
        )
        if response.status_code != 200:
            raise RuntimeError(f"GPT token refresh failed with HTTP {response.status_code}.")
        refreshed = response.json()
        tokens["api_token"] = refreshed.get("apiToken", tokens["api_token"])
        tokens["refresh_token"] = refreshed.get("refreshToken", tokens["refresh_token"])

    def generate(request: dict[str, Any]) -> dict[str, Any]:
        payload = {
            "model": model,
            "messages": request["messages"],
            "tools": request.get("tools", []),
            "tool_choice": "auto",
            "temperature": 0,
            "max_tokens": 2000,
        }
        response = post(
            api_url,
            json=payload,
            headers=request_headers(),
            timeout=timeout_seconds,
        )
        if response.status_code == 401:
            with token_lock:
                refresh_tokens()
                response = post(
                    api_url,
                    json=payload,
                    headers=request_headers(),
                    timeout=timeout_seconds,
                )
        if response.status_code != 200:
            raise RuntimeError(f"GPT request failed with HTTP {response.status_code}.")

        choices = response.json().get("choices", [])
        if not choices:
            raise RuntimeError("GPT returned no completion choices.")
        message = choices[0].get("message") or {}
        tool_calls = message.get("tool_calls") or []
        if tool_calls:
            calls = []
            for call in tool_calls:
                function = call.get("function") or {}
                arguments = function.get("arguments", "{}")
                if isinstance(arguments, str):
                    arguments = json.loads(arguments)
                calls.append({"name": function["name"], "arguments": arguments})
            return {"toolCalls": calls}

        content = message.get("content")
        if isinstance(content, str):
            return {"content": content}
        raise RuntimeError("GPT returned neither a tool call nor assistant text.")

    def search_loaded_documents(query: str) -> str:
        """Search the current document corpus and return source excerpts."""
        chunks = retrieve_chunks(corpus_id, query[:500], top_k=4)
        results = [
            {
                "source": chunk["source_name"],
                "chunk_id": chunk["chunk_id"],
                "excerpt": chunk["content"][:3000],
            }
            for chunk in chunks
        ]
        return json.dumps(results, ensure_ascii=False) if results else "No matching excerpts found."

    search_tool = define_tool(
        search_loaded_documents,
        name="search_loaded_documents",
        description="Search only the currently loaded documents. Returns up to four source-attributed excerpts with chunk IDs. Read-only.",
    )

    async def run_agent() -> str:
        toolkit = await create_toolkit(builtins=False, extra_tools=[search_tool])
        client = create_in_process_client(
            model=model,
            generate=generate,
            max_turns=4,
            system_prompt=(
                "Answer questions using the currently loaded documents. Search them with "
                "search_loaded_documents before answering document-specific questions. "
                "Cite source names and chunk IDs. If no matching evidence is found, say so."
            ),
        )
        try:
            result = await client.run(question, toolkit=toolkit)
            return result.text
        finally:
            await toolkit.close()

    answer = asyncio.run(run_agent())
    return answer, tokens["api_token"], tokens["refresh_token"]