"""Stage 3: LLM-based Markdown reconstruction with export_only, Bedrock, and OpenAI-compat modes."""

from __future__ import annotations

from excel_doc2md.stage3_reconstruct.chunker import HtmlChunk, chunk_sheet_html
from excel_doc2md.stage3_reconstruct.index_builder import render_book_index_markdown
from excel_doc2md.stage3_reconstruct.prompt_builder import (
    PromptTemplate,
    format_prompt_dump,
    load_prompt_template,
    render_user_prompt,
)
from excel_doc2md.stage3_reconstruct.providers import (
    BedrockClaudeProvider,
    LLMProvider,
    LLMResponse,
    OpenAICompatibleProvider,
    call_with_retry,
    create_provider,
)
from excel_doc2md.stage3_reconstruct.runner import (
    merge_chunk_markdowns,
    run_stage3,
    strip_outer_markdown_fence,
)

__all__ = [
    "BedrockClaudeProvider",
    "HtmlChunk",
    "LLMProvider",
    "LLMResponse",
    "OpenAICompatibleProvider",
    "PromptTemplate",
    "call_with_retry",
    "chunk_sheet_html",
    "create_provider",
    "format_prompt_dump",
    "load_prompt_template",
    "merge_chunk_markdowns",
    "render_book_index_markdown",
    "render_user_prompt",
    "run_stage3",
    "strip_outer_markdown_fence",
]
