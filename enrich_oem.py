#!/usr/bin/env python3
"""Enrich an Excel workbook with OEM filter numbers using the OpenAI API."""

from __future__ import annotations

import argparse
import json
import os
import sys
import time
from pathlib import Path
from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:
    from openpyxl.worksheet.worksheet import Worksheet
else:
    Worksheet = Any


OEM_SYSTEM_PROMPT = """You are an expert in automotive, truck, agricultural, industrial and heavy equipment filter cross-reference data.

You have access to web search.

Your task is to find OEM / original equipment part numbers for the given filter and return only sourced results.

Return valid JSON only.

Schema:
{
  "variants": [
    {
      "number": "string",
      "manufacturer": "string",
      "source_url": "string",
      "source_title": "string",
      "evidence": "string"
    }
  ]
}

Rules:
- Use web search.
- Return only OEM or original equipment numbers.
- Do not return aftermarket replacement filter numbers unless the source clearly identifies them as OEM or original equipment numbers.
- Every returned variant must have a real source_url.
- source_url must start with http:// or https://.
- source_url must point to the page where the OEM number or cross-reference can be checked.
- Do not invent URLs.
- Do not invent OEM numbers.
- Do not use source descriptions instead of URLs.
- Prefer official manufacturer/catalogue/cross-reference sources.
- Remove duplicates by OEM number.
- If no reliable OEM numbers are found, return {"variants": []}.
- Do not include markdown.
- Do not include explanations outside JSON.
"""


class UnsupportedWebSearchError(RuntimeError):
    """Raised when the SDK or selected model cannot use OpenAI web search."""


def cell_text(value: Any) -> str:
    """Convert a worksheet cell value to a clean prompt fragment."""
    if value is None:
        return ""
    text = str(value).strip()
    return " ".join(text.split())


def load_env_file(path: str = ".env") -> None:
    """Load simple KEY=VALUE pairs from a .env file without overwriting env vars."""
    env_path = Path(path)
    if not env_path.exists():
        return

    try:
        lines = env_path.read_text(encoding="utf-8").splitlines()
    except OSError as exc:
        print(f"Warning: could not read {env_path}: {exc}", file=sys.stderr)
        return

    for line in lines:
        stripped = line.strip()
        if not stripped or stripped.startswith("#") or "=" not in stripped:
            continue
        key, value = stripped.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value


def build_query(row: tuple[Any, ...]) -> str:
    """Build the exact OpenAI query from columns A, B, C and F.

    The row can be either a full openpyxl row tuple or any tuple/list where
    indexes 0, 1, 2 and 5 represent columns A, B, C and F.
    """
    parts = []
    for index in (0, 1, 2, 5):
        if index < len(row):
            text = cell_text(row[index])
            if text:
                parts.append(text)
    parts.append("Найди OEM номера этого фильтра")
    return " ".join(parts)


def build_user_prompt(query: str) -> str:
    """Build the row-level prompt sent to the Responses API."""
    return f"""Find sourced OEM numbers for this filter.

Filter query: {query}

Use web search.
Return only OEM numbers that have a real source URL.

For every result, return:
- number
- manufacturer
- source_url
- source_title
- evidence

Return JSON only."""


def extract_response_text(response: Any) -> str:
    """Extract text from an OpenAI Responses API response."""
    output_text = getattr(response, "output_text", None)
    if isinstance(output_text, str):
        return output_text

    chunks = []
    for output_item in getattr(response, "output", []) or []:
        for content_item in getattr(output_item, "content", []) or []:
            text = getattr(content_item, "text", None)
            if isinstance(text, str):
                chunks.append(text)
    return "".join(chunks)


def call_openai_for_oem(query: str, model: str) -> dict[str, str]:
    """Call OpenAI Responses API with built-in web search enabled."""
    from openai import OpenAI

    client = OpenAI()
    if not hasattr(client, "responses"):
        raise UnsupportedWebSearchError(
            "This installed OpenAI SDK does not support the Responses API. "
            "Update the openai package with `pip install --upgrade openai`."
        )

    try:
        response = client.responses.create(
            model=model,
            tools=[
                {"type": "web_search"},
            ],
            input=[
                {
                    "role": "system",
                    "content": OEM_SYSTEM_PROMPT,
                },
                {
                    "role": "user",
                    "content": build_user_prompt(query),
                },
            ],
            temperature=0.1,
        )
    except Exception as exc:
        message = str(exc)
        lowered = message.lower()
        if "web_search" in lowered or "web search" in lowered or "responses" in lowered:
            raise UnsupportedWebSearchError(
                "OpenAI web search is not supported by the installed SDK, selected model, "
                f"or account configuration. Update the openai package or use a model that "
                f"supports web search. Original error: {message}"
            ) from exc
        raise

    text = extract_response_text(response)
    if not text:
        raise RuntimeError("OpenAI returned no text output.")
    return {"text": text}


def is_valid_url(value: str) -> bool:
    return isinstance(value, str) and (
        value.startswith("http://") or value.startswith("https://")
    )


def normalize_variant(
    variant: dict[str, Any],
    require_source_url: bool = True,
) -> dict[str, str] | None:
    """Normalize one variant and optionally require a real source URL."""
    number = cell_text(variant.get("number"))
    if not number:
        return None

    source_url = cell_text(variant.get("source_url"))
    if require_source_url and not is_valid_url(source_url):
        return None
    if source_url and not is_valid_url(source_url):
        source_url = ""

    source_title = cell_text(variant.get("source_title"))
    if not source_title:
        source_title = cell_text(variant.get("source"))

    return {
        "number": number,
        "manufacturer": cell_text(variant.get("manufacturer")),
        "source_url": source_url,
        "source_title": source_title,
        "evidence": cell_text(variant.get("evidence")),
    }


def parse_variants(
    response_text: str,
    require_source_url: bool = True,
) -> list[dict[str, str]]:
    """Parse and normalize variants from the model response text."""
    data = json.loads(response_text)
    variants = data.get("variants")
    if not isinstance(variants, list):
        return []

    normalized = []
    for variant in variants:
        if not isinstance(variant, dict):
            continue
        normalized_variant = normalize_variant(variant, require_source_url=require_source_url)
        if normalized_variant:
            normalized.append(normalized_variant)
    return normalized


def recover_json_response(response_text: str, model: str) -> str:
    """Ask the model once to convert a malformed response into valid JSON."""
    from openai import OpenAI

    client = OpenAI()
    response = client.chat.completions.create(
        model=model,
        response_format={"type": "json_object"},
        messages=[
            {
                "role": "system",
                "content": (
                    "Convert the user's text into valid JSON only. The JSON must "
                    'have exactly this top-level shape: {"variants": []}. Preserve '
                    "only OEM variants that are clearly present in the text. "
                    "Keep source_url only when it is a real http:// or https:// URL."
                ),
            },
            {"role": "user", "content": response_text},
        ],
    )
    return response.choices[0].message.content or ""


def normalize_number_key(number: str) -> str:
    """Normalize a part number for duplicate detection."""
    return "".join(ch for ch in number.upper() if ch.isalnum())


def deduplicate_variants(variants: list[dict[str, str]]) -> list[dict[str, str]]:
    """Remove duplicate OEM numbers while preserving result order."""
    seen = set()
    deduped = []
    for variant in variants:
        key = normalize_number_key(variant.get("number", ""))
        if not key or key in seen:
            continue
        seen.add(key)
        deduped.append(
            {
                "number": cell_text(variant.get("number")),
                "manufacturer": cell_text(variant.get("manufacturer")),
                "source_url": cell_text(variant.get("source_url")),
                "source_title": cell_text(variant.get("source_title")),
                "evidence": cell_text(variant.get("evidence")),
            }
        )
    return deduped


def load_cache(path: str | None) -> dict[str, Any]:
    """Load a JSON cache file keyed by exact query string."""
    if not path:
        return {}
    cache_path = Path(path)
    if not cache_path.exists():
        return {}
    try:
        with cache_path.open("r", encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, json.JSONDecodeError) as exc:
        print(f"Warning: could not load cache {cache_path}: {exc}", file=sys.stderr)
        return {}
    if not isinstance(data, dict):
        print(f"Warning: cache {cache_path} is not a JSON object; ignoring it.", file=sys.stderr)
        return {}
    return data


def save_cache(path: str | None, cache: dict[str, Any]) -> None:
    """Save the JSON cache if a cache path was provided."""
    if not path:
        return
    cache_path = Path(path)
    cache_path.parent.mkdir(parents=True, exist_ok=True)
    with cache_path.open("w", encoding="utf-8") as handle:
        json.dump(cache, handle, ensure_ascii=False, indent=2, sort_keys=True)
        handle.write("\n")


def get_variants_for_query(
    query: str,
    model: str,
    cache: dict[str, Any],
    cache_path: str | None,
    require_source_url: bool = True,
) -> list[dict[str, str]]:
    """Resolve one query through cache or OpenAI, with one JSON recovery attempt."""
    cached = cache.get(query)
    if isinstance(cached, dict) and isinstance(cached.get("variants"), list):
        cached_variants = parse_cached_variants(cached, require_source_url=require_source_url)
        if cached_variants or not cached["variants"] or not require_source_url:
            return deduplicate_variants(cached_variants)
        print(
            f"Cached variants for query '{query}' do not contain source_url values; refreshing.",
            file=sys.stderr,
        )

    raw_text = ""
    try:
        raw_response = call_openai_for_oem(query, model)
        raw_text = raw_response.get("text", "")
        variants = parse_variants(raw_text, require_source_url=require_source_url)
    except UnsupportedWebSearchError:
        raise
    except json.JSONDecodeError as exc:
        print(f"JSON parse failed for query '{query}': {exc}. Trying recovery.", file=sys.stderr)
        try:
            recovered_text = recover_json_response(raw_text, model)
            variants = parse_variants(recovered_text, require_source_url=require_source_url)
        except Exception as recovery_exc:  # noqa: BLE001 - row-level failures must not stop the run.
            print(f"JSON recovery failed for query '{query}': {recovery_exc}", file=sys.stderr)
            variants = []
    except Exception as exc:  # noqa: BLE001 - row-level failures must not stop the run.
        print(f"OpenAI call failed for query '{query}': {exc}", file=sys.stderr)
        variants = []

    variants = deduplicate_variants(variants)
    cache[query] = {"variants": variants}
    save_cache(cache_path, cache)
    return variants


def parse_cached_variants(
    cached: dict[str, Any],
    require_source_url: bool = True,
) -> list[dict[str, str]]:
    """Normalize variants loaded from cache without requiring JSON text."""
    variants = cached.get("variants")
    if not isinstance(variants, list):
        return []
    normalized = []
    for variant in variants:
        if not isinstance(variant, dict):
            continue
        normalized_variant = normalize_variant(variant, require_source_url=require_source_url)
        if normalized_variant:
            normalized.append(normalized_variant)
    return normalized


def select_sheet(workbook: Any, sheet_name: str | None) -> Worksheet:
    """Select the requested worksheet or the workbook's active worksheet."""
    if sheet_name:
        if sheet_name not in workbook.sheetnames:
            names = ", ".join(workbook.sheetnames)
            raise ValueError(f"Sheet '{sheet_name}' was not found. Available sheets: {names}")
        return workbook[sheet_name]
    return workbook.active


def write_oem_headers(sheet: Worksheet, start_column: int, max_variants: int) -> None:
    """Write dynamic OEM headers into row 1."""
    for index in range(max_variants):
        group_column = start_column + (index * 5)
        label = index + 1
        sheet.cell(row=1, column=group_column, value=f"OEM {label} Number")
        sheet.cell(row=1, column=group_column + 1, value=f"OEM {label} Manufacturer")
        sheet.cell(row=1, column=group_column + 2, value=f"OEM {label} Source URL")
        sheet.cell(row=1, column=group_column + 3, value=f"OEM {label} Source Title")
        sheet.cell(row=1, column=group_column + 4, value=f"OEM {label} Evidence")


def write_oem_values(
    sheet: Worksheet,
    row_number: int,
    start_column: int,
    variants: list[dict[str, str]],
) -> None:
    """Write OEM variants for one row."""
    for index, variant in enumerate(variants):
        group_column = start_column + (index * 5)
        sheet.cell(row=row_number, column=group_column, value=variant.get("number", ""))
        sheet.cell(row=row_number, column=group_column + 1, value=variant.get("manufacturer", ""))
        sheet.cell(row=row_number, column=group_column + 2, value=variant.get("source_url", ""))
        sheet.cell(row=row_number, column=group_column + 3, value=variant.get("source_title", ""))
        sheet.cell(row=row_number, column=group_column + 4, value=variant.get("evidence", ""))


def process_workbook(
    input_path: str,
    output_path: str,
    sheet_name: str | None = None,
    start_row: int = 2,
    model: str = "gpt-4.1-mini",
    sleep_seconds: float = 0.5,
    limit: int | None = None,
    cache_path: str | None = None,
    require_source_url: bool = True,
) -> None:
    """Read workbook rows, call OpenAI, append dynamic OEM columns and save output."""
    from openpyxl import load_workbook

    load_env_file()
    workbook = load_workbook(input_path)
    sheet = select_sheet(workbook, sheet_name)
    original_max_column = sheet.max_column
    cache = load_cache(cache_path)
    row_results: list[tuple[int, list[dict[str, str]]]] = []
    processed_rows = 0

    for row_number in range(start_row, sheet.max_row + 1):
        row_values = tuple(sheet.cell(row=row_number, column=col).value for col in range(1, 7))
        query = build_query(row_values)
        prompt_values_empty = all(not cell_text(row_values[index]) for index in (0, 1, 2, 5))
        if prompt_values_empty:
            row_results.append((row_number, []))
            continue
        if limit is not None and processed_rows >= limit:
            break

        processed_rows += 1
        print(f"Processing row {row_number}: {query}")
        variants = get_variants_for_query(
            query,
            model,
            cache,
            cache_path,
            require_source_url=require_source_url,
        )
        row_results.append((row_number, variants))

        if sleep_seconds > 0 and processed_rows != limit:
            time.sleep(sleep_seconds)

    max_variants = max((len(variants) for _, variants in row_results), default=0)
    oem_start_column = original_max_column + 1
    if max_variants:
        write_oem_headers(sheet, oem_start_column, max_variants)
        for row_number, variants in row_results:
            write_oem_values(sheet, row_number, oem_start_column, variants)

    output_file = Path(output_path)
    output_file.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_file)
    save_cache(cache_path, cache)
    print(f"Saved enriched workbook to {output_file}")


def positive_int(value: str) -> int:
    parsed = int(value)
    if parsed < 1:
        raise argparse.ArgumentTypeError("must be a positive integer")
    return parsed


def non_negative_float(value: str) -> float:
    parsed = float(value)
    if parsed < 0:
        raise argparse.ArgumentTypeError("must be zero or greater")
    return parsed


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Enrich an Excel file with OEM filter numbers using OpenAI."
    )
    parser.add_argument("input", help="Path to the input .xlsx file")
    parser.add_argument("output", help="Path to the output .xlsx file")
    parser.add_argument("--sheet", help="Worksheet name. Defaults to the active sheet.")
    parser.add_argument("--start-row", type=positive_int, default=2, help="First data row.")
    parser.add_argument("--model", default="gpt-4.1-mini", help="OpenAI model name.")
    parser.add_argument("--sleep", type=non_negative_float, default=0.5, help="Delay between API calls.")
    parser.add_argument("--limit", type=positive_int, help="Process only the first N non-empty data rows.")
    parser.add_argument("--cache", help="Path to a JSON cache file.")
    parser.add_argument(
        "--require-source-url",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="Discard variants without a real http:// or https:// source_url. Default: true.",
    )

    args = parser.parse_args()
    try:
        process_workbook(
            input_path=args.input,
            output_path=args.output,
            sheet_name=args.sheet,
            start_row=args.start_row,
            model=args.model,
            sleep_seconds=args.sleep,
            limit=args.limit,
            cache_path=args.cache,
            require_source_url=args.require_source_url,
        )
    except UnsupportedWebSearchError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        raise SystemExit(2) from exc


if __name__ == "__main__":
    main()
