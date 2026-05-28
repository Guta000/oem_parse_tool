# OEM Filter Enrichment CLI

Small Python CLI tool that reads an Excel workbook, uses the OpenAI Responses API with built-in web search to find sourced OEM filter numbers from columns A, B, C and F, and writes a new workbook with dynamic OEM result columns appended.

## Install

From the project directory:

```bash
cd /oem_parse_tool
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Configure

Create a `.env` file in `/oem_parse_tool`:

```bash
OPENAI_API_KEY=your_api_key_here
```

Required configuration:

- Valid `OPENAI_API_KEY` in `.env` or in your shell environment
- Python dependencies installed from `requirements.txt`
- Input `.xlsx` file available locally

## Usage

Run from `/oem_parse_tool` with the virtual environment activated:

```bash
source .venv/bin/activate
```

Recommended test run first:

```bash
python enrich_oem.py input/filters.xlsx output/test.xlsx --limit 5 --sleep 0.5 --cache cache.json
```

Full run:

```bash
python enrich_oem.py input/filters.xlsx output/enriched_filters.xlsx --cache cache.json --require-source-url
```

Optional arguments:

```bash
python enrich_oem.py input/filters.xlsx output.xlsx \
  --sheet Sheet1 \
  --start-row 2 \
  --model gpt-4.1-mini \
  --sleep 0.5 \
  --limit 10 \
  --cache cache.json \
  --require-source-url
```

Options:

- `--sheet SheetName`: choose a worksheet by name. If omitted, the active sheet is used.
- `--start-row 2`: first data row. Default is `2`, assuming row 1 has headers.
- `--model gpt-4.1-mini`: OpenAI model to use. Default is `gpt-4.1-mini`.
- `--sleep 0.5`: delay between API calls in seconds. Default is `0.5`.
- `--limit 5`: process only the first N non-empty data rows. Useful for testing.
- `--cache cache.json`: reuse previous OpenAI results for the same exact query string.
- `--require-source-url`: discard variants without a real `http://` or `https://` source URL. This is enabled by default.
- `--no-require-source-url`: keep parsed variants even if they do not have a valid URL. This is mostly useful for debugging.

The tool requires an OpenAI model and SDK version that support the Responses API web search tool. If web search is not supported, the tool exits with a clear error asking you to update the OpenAI SDK or choose a web-search-capable model.

Old cache files that only contain the previous `source` text field are not treated as valid sourced results when `--require-source-url` is enabled. Those entries are refreshed with web search.

## Input Columns

Only these columns are used for the OpenAI query:

- Column A: filter brand
- Column B: filter article / part number
- Column C: product name / description
- Column F: filter type

The query format is:

```text
{Column A} {Column B} {Column C} {Column F} Найди OEM номера этого фильтра
```

Empty parts are ignored.

## Output

The output workbook preserves the original rows and columns, then appends dynamic OEM columns after the last existing column. Each OEM result uses five columns:

- `OEM 1 Number`
- `OEM 1 Manufacturer`
- `OEM 1 Source URL`
- `OEM 1 Source Title`
- `OEM 1 Evidence`
- `OEM 2 Number`
- `OEM 2 Manufacturer`
- `OEM 2 Source URL`
- `OEM 2 Source Title`
- `OEM 2 Evidence`
- and so on

The number of OEM column groups is based on the maximum number of variants found for any processed row.
