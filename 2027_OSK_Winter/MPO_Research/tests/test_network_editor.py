"""Validate drawing exchange, routing rules and configured GNS3 export."""
import importlib.util
import json
from pathlib import Path
import sys
import tempfile
from types import ModuleType
import unittest
from unittest.mock import patch

ROOT=Path(__file__).resolve().parents[1]
spec=importlib.util.spec_from_file_location("network_editor_under_test",ROOT/"colab/network_editor.py")
editor=importlib.util.module_from_spec(spec)
spec.loader.exec_module(editor)


class NetworkEditorTests(unittest.TestCase):
    def test_cable_cut_and_alternate_spine(self):
        model=editor.research_model()
        model["links"][0]["enabled"]=False
        self.assertEqual(editor.connectivity(model)["connected_pairs"],6)
        next(link for link in model["links"] if link["id"]=="S2L1")["enabled"]=False
        self.assertEqual(editor.connectivity(model)["connected_pairs"],3)

    def test_leaf_transit_requires_generic_graph_mode(self):
        model=editor.research_model()
        for link in model["links"]:
            if link["id"] in ("S1L1","S2L2"):
                link["enabled"]=False
        self.assertEqual(editor.connectivity(model)["connected_pairs"],5)
        model["routing_mode"]="graph"
        self.assertEqual(editor.connectivity(model)["connected_pairs"],6)

    def test_duplicate_physical_port_is_rejected(self):
        model=editor.research_model()
        model["links"].append({**model["links"][0],"id":"duplicate"})
        with self.assertRaisesRegex(ValueError,"one cable"):
            editor.validate_model(model)

    def test_html_labels_cannot_close_the_script(self):
        model=editor.research_model()
        model["nodes"][0]["label"]="</script><img src=x onerror=alert(1)>"
        markup=editor.editor_html(model)
        self.assertEqual(markup.count("</script>"),1)
        self.assertNotIn("<img",markup)

    def test_configured_gns3_preserves_positions_and_rejects_rewiring(self):
        model=editor.research_model()
        model["nodes"][0]["x"]=400
        with tempfile.TemporaryDirectory() as directory:
            path=editor.export_research_gns3(model,Path(directory)/"model.gns3")
            project=json.loads(path.read_text())
            self.assertEqual(len(project["topology"]["links"]),12)
            self.assertEqual(project["topology"]["nodes"][0]["x"],-200)
            model["links"].pop()
            with self.assertRaisesRegex(ValueError,"wiring"):
                editor.export_research_gns3(model,path)

    @unittest.skipUnless(importlib.util.find_spec("IPython"),"Requires notebook display")
    def test_callback_validates_before_replacing_saved_model(self):
        callbacks={}
        google=ModuleType("google")
        colab=ModuleType("google.colab")
        colab.output=ModuleType("google.colab.output")
        colab.output.register_callback=lambda name,callback:callbacks.update({name:callback})
        google.colab=colab
        with tempfile.TemporaryDirectory() as directory:
            with patch.dict(sys.modules,{"google":google,"google.colab":colab}),patch("IPython.display.display"):
                path=editor.display_editor(directory)
            save=next(iter(callbacks.values()))
            model=editor.research_model()
            model["nodes"][0]["label"]="edited spine"
            save(model)
            self.assertEqual(json.loads(path.read_text())["nodes"][0]["label"],"edited spine")
            previous=path.read_text()
            model["nodes"][0]["ports"]=0
            with self.assertRaises(ValueError):
                save(model)
            self.assertEqual(path.read_text(),previous)


if __name__=="__main__":
    unittest.main()
