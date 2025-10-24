import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT

from app.docx_generator import (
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
            _ensure_graphviz_available()
        except DocumentGenerationError as exc:  # pragma: no cover - skip when graphviz missing
            raise unittest.SkipTest(f"Graphviz not available: {exc}")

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

        _add_tree_graph(document, item)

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


if __name__ == "__main__":  # pragma: no cover
    unittest.main()
