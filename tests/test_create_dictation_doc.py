import importlib.util
import tempfile
import unittest
import zipfile
from pathlib import Path

from docx import Document


ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "create_dictation_doc.py"


def load_module():
    spec = importlib.util.spec_from_file_location("create_dictation_doc", SCRIPT)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


class DictationGeneratorTests(unittest.TestCase):
    def test_rejects_empty_items(self):
        module = load_module()
        with self.assertRaisesRegex(ValueError, "至少提供一个词语"):
            module.validate_items([])

    def test_preserves_exact_user_order(self):
        module = load_module()
        items = [
            {"text": "桂花", "pinyin": ["guì", "huā"]},
            {"text": "故乡", "pinyin": ["gù", "xiāng"]},
            {"text": "时节", "pinyin": ["shí", "jié"]},
        ]
        self.assertEqual(module.validate_items(items), items)

    def test_requires_one_pinyin_syllable_per_hanzi(self):
        module = load_module()
        with self.assertRaisesRegex(ValueError, "逐字对应"):
            module.validate_items([{"text": "木兰花", "pinyin": ["mù", "lán"]}])

    def test_reads_layout_contract_from_bundled_html_template(self):
        module = load_module()
        contract = module.load_template_contract()
        self.assertEqual(contract["word_columns"], 6)
        self.assertEqual(contract["idiom_columns"], 3)
        self.assertEqual(contract["tian_px"], 46)
        self.assertEqual(contract["grid_color"], "D94B4B")
        self.assertEqual(contract["pinyin_color"], "1A1A1A")
        self.assertEqual(contract["pinyin_px"], 15)
        self.assertEqual(contract["tian_gap_px"], 2)

    def test_four_character_word_fits_one_column_with_grid_gaps(self):
        module = load_module()
        used_width = module.TIAN_DXA * 4 + module.TIAN_GAP_DXA * 3
        idiom_column_width = module.USABLE_WIDTH_DXA // module.TEMPLATE_CONTRACT["idiom_columns"]
        self.assertLessEqual(used_width, idiom_column_width)

    def test_word_columns_adapt_to_longest_item_without_shrinking_grids(self):
        module = load_module()
        two_character = [{"text": "桂花", "pinyin": ["guì", "huā"]}]
        three_character = [{"text": "木兰花", "pinyin": ["mù", "lán", "huā"]}]
        self.assertEqual(module.columns_for_items(two_character, preferred=6), 6)
        self.assertEqual(module.columns_for_items(three_character, preferred=6), 4)

    def test_content_rows_group_two_character_then_three_character_then_idioms(self):
        module = load_module()
        items = [
            {"text": "桂花", "pinyin": ["guì", "huā"]},
            {"text": "木兰花", "pinyin": ["mù", "lán", "huā"]},
            {"text": "故乡", "pinyin": ["gù", "xiāng"]},
            {"text": "诗词歌赋", "pinyin": ["shī", "cí", "gē", "fù"]},
            {"text": "老婆婆", "pinyin": ["lǎo", "pó", "po"]},
            {"text": "豺狼虎豹", "pinyin": ["chái", "láng", "hǔ", "bào"]},
        ]

        rows = module._content_rows(items)

        self.assertEqual([columns for _, columns, _ in rows], [6, 4, 3])
        self.assertEqual(
            [item["text"] for _, _, row in rows for item in row],
            ["桂花", "故乡", "木兰花", "老婆婆", "诗词歌赋", "豺狼虎豹"],
        )

    def test_generated_docx_uses_six_four_three_columns_for_length_groups(self):
        module = load_module()
        items = [
            {"text": "桂花", "pinyin": ["guì", "huā"]},
            {"text": "木兰花", "pinyin": ["mù", "lán", "huā"]},
            {"text": "故乡", "pinyin": ["gù", "xiāng"]},
            {"text": "诗词歌赋", "pinyin": ["shī", "cí", "gē", "fù"]},
        ]

        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "length-grouped.docx"
            module.create_document(items, out)
            doc = Document(out)

        self.assertEqual([len(table.columns) for table in doc.tables], [6, 4, 3])
        self.assertEqual(len(doc.inline_shapes), 4)

    def test_groups_four_character_items_last_and_preserves_relative_order(self):
        module = load_module()
        items = [
            {"text": "父爱", "pinyin": ["fù", "ài"]},
            {"text": "诗词歌赋", "pinyin": ["shī", "cí", "gē", "fù"]},
            {"text": "渔船", "pinyin": ["yú", "chuán"]},
            {"text": "豺狼虎豹", "pinyin": ["chái", "láng", "hǔ", "bào"]},
        ]
        words, idioms = module.group_items(items)
        self.assertEqual([item["text"] for item in words], ["父爱", "渔船"])
        self.assertEqual([item["text"] for item in idioms], ["诗词歌赋", "豺狼虎豹"])

    def test_repeats_header_after_thirteen_six_column_content_rows(self):
        module = load_module()
        items = [{"text": "桂花", "pinyin": ["guì", "huā"]} for _ in range(79)]
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "two-pages.docx"
            module.create_document(items, out)
            doc = Document(out)
            self.assertEqual(len(doc.inline_shapes), 6)
            self.assertEqual(len([t for t in doc.tables if len(t.columns) == 6]), 2)

    def test_same_input_produces_same_document_xml(self):
        module = load_module()
        items = [{"text": "桂花", "pinyin": ["guì", "huā"]}]
        with tempfile.TemporaryDirectory() as tmp:
            first = Path(tmp) / "first.docx"
            second = Path(tmp) / "second.docx"
            module.create_document(items, first)
            module.create_document(items, second)
            with zipfile.ZipFile(first) as package:
                first_xml = package.read("word/document.xml")
            with zipfile.ZipFile(second) as package:
                second_xml = package.read("word/document.xml")
            self.assertEqual(first_xml, second_xml)

    def test_generates_a4_adaptive_column_docx_with_one_grid_per_hanzi(self):
        module = load_module()
        items = [
            {"text": "桂花", "pinyin": ["guì", "huā"]},
            {"text": "木兰花", "pinyin": ["mù", "lán", "huā"]},
        ]
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "dictation.docx"
            module.create_document(items, out)
            self.assertTrue(out.exists())
            doc = Document(out)
            section = doc.sections[0]
            self.assertAlmostEqual(section.page_width.cm, 21.0, places=1)
            self.assertAlmostEqual(section.page_height.cm, 29.7, places=1)
            self.assertAlmostEqual(section.top_margin.cm, 0.8, places=1)
            self.assertAlmostEqual(section.bottom_margin.cm, 0.8, places=1)
            outer_tables = [t for t in doc.tables if len(t.columns) == 4]
            self.assertEqual(len(outer_tables), 1)
            self.assertEqual(len(doc.inline_shapes), 3)
            with zipfile.ZipFile(out) as package:
                xml = package.read("word/document.xml")
            self.assertEqual(xml.count(b"TianGrid"), 5)
            self.assertEqual(xml.count(b"w:noWrap"), 5)
            self.assertIn(b'w:color w:val="1A1A1A"', xml)
            self.assertIn(b'w:sz w:val="23"', xml)
            self.assertIn(b'w:cantSplit', xml)

    def test_thirty_six_mixed_items_fit_on_one_page_with_two_groups(self):
        module = load_module()
        words = [{"text": "桂花", "pinyin": ["guì", "huā"]} for _ in range(28)]
        idioms = [
            {"text": "诗词歌赋", "pinyin": ["shī", "cí", "gē", "fù"]}
            for _ in range(8)
        ]
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "one-page.docx"
            module.create_document(words + idioms, out)
            doc = Document(out)
            self.assertEqual(len(doc.inline_shapes), 4)
            self.assertEqual(len([t for t in doc.tables if len(t.columns) == 6]), 1)
            self.assertEqual(len([t for t in doc.tables if len(t.columns) == 3]), 1)


if __name__ == "__main__":
    unittest.main()
