import tempfile
import unittest
from pathlib import Path
from typing import List

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from PIL import Image
from unittest.mock import patch

import app.services.docx_generator as docx_module
from app.services.docx_generator import (
    DocumentGenerationError,
    _add_tree_graph,
    _ensure_graphviz_available,
    _set_default_styles,
)

WPD_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"


class TreeGraphDocxTestCase(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:  # pragma: no cover - only runs in tests
        try:
            # should test!
            _ensure_graphviz_available()
        except DocumentGenerationError as exc:  # pragma: no cover - skip when graphviz missing
            raise unittest.SkipTest(f"Graphviz not available: {exc}")

    def _render_tree_graph(self, document: Document, item: dict) -> List[str]:
        captured_sources: List[str] = []

        def fake_render(self, filename: str, format: str = "png", cleanup: bool = True) -> str:
            output_path = Path(f"{filename}.{format}")
            output_path.parent.mkdir(parents=True, exist_ok=True)
            Image.new("RGB", (200, 200), "white").save(output_path)
            captured_sources.append(self.source)
            return output_path.as_posix()

        with patch.object(docx_module.Digraph, "render", new=fake_render):
            _add_tree_graph(document, item)

        return captured_sources

    def test_tree_graph_adds_image_relationship(self) -> None:
        document = Document()
        _set_default_styles(document)
        initial_image_count = sum(
            1 for rel in document.part.rels.values() if rel.reltype == RT.IMAGE
        )
        
        item = {
            "type": "tree_graph",
            "title": "Demo graph",
            "nodes": [
                {"index": 0, "text": "Root", "connected": [1, 2]},
                {"index": 1, "text": "Leaf A", "connected": []},
                {"index": 2, "text": "Leaf B", "connected": []},
            ],
        }

        captured_sources = self._render_tree_graph(document, item)

        final_image_count = sum(
            1 for rel in document.part.rels.values() if rel.reltype == RT.IMAGE
        )
        self.assertGreater(final_image_count, initial_image_count)

        wrap_nodes = document.element.xpath(
            ".//wp:wrapTopAndBottom",
            namespaces={"wp": WPD_NS},
        )
        self.assertTrue(wrap_nodes)

        with tempfile.TemporaryDirectory() as tmpdir:
            output_path = Path(tmpdir) / "tree_graph_test.docx"
            document.save(output_path)
            self.assertTrue(output_path.exists())

        self.assertTrue(captured_sources, "Graphviz DOT source was not captured")
        combined_source = "\n".join(captured_sources)
        self.assertIn("shape=\"box\"", combined_source)
        self.assertIn("fixedsize=\"false\"", combined_source)
        self.assertIn("rankdir=\"TB\"", combined_source)

    def test_tree_graph_orientation_horizontal(self) -> None:
        document = Document()
        _set_default_styles(document)

        item = {
            "type": "tree_graph",
            "title": "Horizontal graph",
            "orientation": "horizontal",
            "nodes": [
                {"index": 0, "text": "Root", "connected": [1]},
                {"index": 1, "text": "Child", "connected": [2]},
                {"index": 2, "text": "Leaf", "connected": []},
            ],
        }

        captured_sources = self._render_tree_graph(document, item)
        self.assertTrue(captured_sources)
        combined_source = "\n".join(captured_sources)
        self.assertIn("rankdir=\"LR\"", combined_source)


if __name__ == "__main__":  # pragma: no cover
    unittest.main()
