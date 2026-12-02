"""common.py のテスト。実行: python -m unittest test_common"""

import unittest
from pathlib import Path

from common import EN_ENCODINGS, JA_ENCODINGS, ScannedPDFError, read_source, split_into_chunks

SAMPLES = Path(__file__).parent / "samples"


class SplitIntoChunksTest(unittest.TestCase):
    def check(self, text: str, max_chars: int) -> None:
        chunks = split_into_chunks(text, max_chars)
        self.assertEqual("".join(chunks), text)  # 1文字も失わない
        self.assertTrue(all(0 < len(c) <= max_chars for c in chunks))

    def test_lines(self):
        self.check("第1条 目的\n本契約は…。\n\nArticle 2\nThe parties agree.\n", 15)

    def test_long_line_split_at_sentence_end(self):
        text = "これは文です。" * 50 + "Is it? Yes! " * 50
        self.check(text, 100)
        self.assertTrue(split_into_chunks(text, 100)[0].endswith("。"))

    def test_long_sentence_without_punctuation(self):
        self.check("あ" * 250, 100)


class ReadSourceTest(unittest.TestCase):
    def test_samples(self):
        for name, encodings, expected in (
            ("sample_contract_en.txt", EN_ENCODINGS, "Agreement"),
            ("sample_contract_en.docx", EN_ENCODINGS, "Agreement"),
            ("sample_contract_en.pdf", EN_ENCODINGS, "Agreement"),
            ("sample_contract_ja.txt", JA_ENCODINGS, "第1条"),
            ("sample_contract_ja.docx", JA_ENCODINGS, "第1条"),
            ("sample_contract_ja.pdf", JA_ENCODINGS, "第1条"),
        ):
            with self.subTest(name):
                self.assertIn(expected, read_source(SAMPLES / name, encodings))

    def test_scanned_pdf(self):
        with self.assertRaises(ScannedPDFError):
            read_source(SAMPLES / "sample_contract_en_scan.pdf", EN_ENCODINGS)


if __name__ == "__main__":
    unittest.main()
