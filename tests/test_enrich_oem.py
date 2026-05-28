import json
import sys
import unittest
from pathlib import Path

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import enrich_oem


class EnrichOemTests(unittest.TestCase):
    def test_parse_valid_sourced_variants(self):
        response_text = json.dumps(
            {
                "variants": [
                    {
                        "number": "RE500710",
                        "manufacturer": "John Deere",
                        "source_url": "https://example.com/catalog",
                        "source_title": "John Deere parts catalog",
                        "evidence": "The page lists RE500710 as an OEM filter.",
                    }
                ]
            }
        )

        variants = enrich_oem.parse_variants(response_text)

        self.assertEqual(
            variants,
            [
                {
                    "number": "RE500710",
                    "manufacturer": "John Deere",
                    "source_url": "https://example.com/catalog",
                    "source_title": "John Deere parts catalog",
                    "evidence": "The page lists RE500710 as an OEM filter.",
                }
            ],
        )

    def test_discard_variants_without_url(self):
        response_text = json.dumps(
            {
                "variants": [
                    {
                        "number": "RE500710",
                        "manufacturer": "John Deere",
                        "source_url": "",
                        "source_title": "John Deere parts catalog",
                        "evidence": "Unsourced result.",
                    },
                    {
                        "number": "1R-0750",
                        "manufacturer": "Caterpillar",
                        "source_url": "Caterpillar parts catalog",
                        "source_title": "Caterpillar parts catalog",
                        "evidence": "Invalid URL value.",
                    },
                ]
            }
        )

        self.assertEqual(enrich_oem.parse_variants(response_text), [])

    def test_old_cached_source_becomes_title_not_url(self):
        cached = {
            "variants": [
                {
                    "number": "LF777",
                    "manufacturer": "Cummins",
                    "source": "Baldwin Cross-Reference",
                }
            ]
        }

        variants = enrich_oem.parse_cached_variants(cached, require_source_url=False)

        self.assertEqual(variants[0]["source_title"], "Baldwin Cross-Reference")
        self.assertEqual(variants[0]["source_url"], "")

    def test_dynamic_excel_columns_use_five_fields_per_variant(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.cell(row=1, column=1, value="Brand")

        variants = [
            {
                "number": "RE500710",
                "manufacturer": "John Deere",
                "source_url": "https://example.com/jd",
                "source_title": "John Deere catalog",
                "evidence": "Found as OEM.",
            },
            {
                "number": "1R-0750",
                "manufacturer": "Caterpillar",
                "source_url": "https://example.com/cat",
                "source_title": "Caterpillar catalog",
                "evidence": "Found as OEM.",
            },
        ]

        enrich_oem.write_oem_headers(sheet, start_column=2, max_variants=2)
        enrich_oem.write_oem_values(sheet, row_number=2, start_column=2, variants=variants)

        headers = [sheet.cell(row=1, column=column).value for column in range(2, 12)]
        values = [sheet.cell(row=2, column=column).value for column in range(2, 12)]

        self.assertEqual(
            headers,
            [
                "OEM 1 Number",
                "OEM 1 Manufacturer",
                "OEM 1 Source URL",
                "OEM 1 Source Title",
                "OEM 1 Evidence",
                "OEM 2 Number",
                "OEM 2 Manufacturer",
                "OEM 2 Source URL",
                "OEM 2 Source Title",
                "OEM 2 Evidence",
            ],
        )
        self.assertEqual(
            values,
            [
                "RE500710",
                "John Deere",
                "https://example.com/jd",
                "John Deere catalog",
                "Found as OEM.",
                "1R-0750",
                "Caterpillar",
                "https://example.com/cat",
                "Caterpillar catalog",
                "Found as OEM.",
            ],
        )


if __name__ == "__main__":
    unittest.main()
