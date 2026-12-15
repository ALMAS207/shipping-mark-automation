import ast
import pathlib
import unittest

ROOT = pathlib.Path(__file__).resolve().parents[1]


def parse_module(path):
    source = path.read_text(encoding="utf-8")
    return ast.parse(source, filename=str(path))


def top_level_names(tree):
    return {
        node.name
        for node in tree.body
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef))
    }


class WorkflowSeparationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.shipping_path = ROOT / "streamlit_app.py"
        cls.packing_path = ROOT / "packing_list_automation.py"
        cls.shipping_tree = parse_module(cls.shipping_path)
        cls.packing_tree = parse_module(cls.packing_path)
        cls.shipping_source = cls.shipping_path.read_text(encoding="utf-8")
        cls.packing_source = cls.packing_path.read_text(encoding="utf-8")

    def test_both_production_modules_parse(self):
        self.assertIsNotNone(self.shipping_tree)
        self.assertIsNotNone(self.packing_tree)

    def test_existing_shipping_mark_entry_points_remain(self):
        names = top_level_names(self.shipping_tree)
        for name in (
            "read_sheets",
            "build_records",
            "make_output",
            "get_packing_style",
            "get_format_styles",
        ):
            with self.subTest(function=name):
                self.assertIn(name, names)

    def test_packing_list_module_keeps_its_separate_entry_point(self):
        names = top_level_names(self.packing_tree)
        for name in (
            "parse_order_pdf",
            "extract_carton_rules",
            "_carton_groups",
            "_write_sheet",
            "generate_packing_list",
            "render_packing_list_module",
        ):
            with self.subTest(function=name):
                self.assertIn(name, names)

    def test_all_supported_ports_remain_declared(self):
        for port in ("SYDNEY", "MELBOURNE", "BRISBANE", "PERTH", "AUCKLAND"):
            with self.subTest(port=port):
                self.assertIn(f'"{port}"', self.packing_source)

    def test_packing_list_module_is_integrated_once(self):
        self.assertEqual(
            self.shipping_source.count("from packing_list_automation import render_packing_list_module"),
            1,
        )
        self.assertEqual(self.shipping_source.count("render_packing_list_module()"), 1)


if __name__ == "__main__":
    unittest.main()
