"""Offline checks for the same workflow used by translate_word and the GUI."""
from pathlib import Path
import sys
import tempfile
import threading
from types import SimpleNamespace
import unittest
from unittest.mock import patch
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from translation_release import word_agents as agents
from translation_release.word_workflow import WordWorkflow


class OfflineClient:
    def __init__(self):
        self.sent = []

    def translate_text(self, texts, **kwargs):
        self.sent.extend(texts)
        return [SimpleNamespace(text="Translated " + text) for text in texts]


class WordTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)
        self.path = self.folder / "example_DE.docm"
        self.client = OfflineClient()
        with ZipFile(self.path, "w") as out:
            out.writestr("word/document.xml", f"""<w:document xmlns:w="{agents.W[1:-1]}">
            <w:body><w:tbl><w:tr><w:tc><w:p>
            <w:r><w:t>Ein</w:t></w:r><w:r><w:t>stellung (</w:t></w:r>
            <w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>Hinweis</w:t></w:r></w:p>
            </w:txbxContent></w:drawing></w:r><w:r><w:t>) eingestellt.</w:t></w:r>
            </w:p></w:tc></w:tr></w:tbl>
            <w:p><w:hyperlink><w:r><w:t>https://example.test</w:t></w:r></w:hyperlink>
            <w:r><w:instrText>PAGE</w:instrText></w:r>
            <w:r><w:rPr><w:b/></w:rPr><w:t>Hinweis</w:t></w:r></w:p>
            </w:body></w:document>""")
            out.writestr("word/header1.xml", f'<w:hdr xmlns:w="{agents.W[1:-1]}">'
                         '<w:p><w:r><w:t>Seite 42</w:t></w:r></w:p></w:hdr>')
            out.writestr("word/vbaProject.bin", b"macro")
            out.writestr("word/media/image.png", b"picture")

    def job(self, **kw):
        return WordWorkflow(self.path, self.folder, "DE", "FR", client=self.client, **kw)

    def test_round_trip(self):
        original = self.path.read_bytes()
        job = self.job()
        result = job.run()
        self.assertEqual(result["completed"], list(job.stages))
        self.assertEqual(result["status"], "verified")
        self.assertEqual(self.client.sent.count("Hinweis"), 1)
        self.assertIn("Einstellung (<icon/>) eingestellt.", self.client.sent)
        self.assertNotIn("https://example.test", self.client.sent)
        self.assertEqual(self.path.read_bytes(), original)
        with ZipFile(job.output) as z:
            xml = z.read("word/document.xml")
            self.assertEqual(xml.count(b"Translated Hinweis"), 2)
            self.assertIn(b"PAGE", xml)
            self.assertIn(b"https://example.test", xml)
            self.assertEqual(z.read("word/vbaProject.bin"), b"macro")
            self.assertIn(b"Translated Seite 42", z.read("word/header1.xml"))

    def test_preview_and_budget(self):
        job = self.job(sample_chars=8)
        self.assertLessEqual(job.run(dry_run=True)["characters"], 8)
        self.assertFalse(self.client.sent)
        job.run()
        self.assertLessEqual(sum(map(len, self.client.sent)), 8)
        self.assertTrue(job.output.name.endswith(".sample.docm"))

    def test_failures_preserve_existing_output(self):
        job = self.job()
        job.output.write_bytes(b"prior")
        for reply in ([], [SimpleNamespace(text="")], [SimpleNamespace(text="marker lost")]):
            with patch.object(self.client, "translate_text", return_value=reply):
                with self.assertRaises(ValueError):
                    job.run()
            self.assertEqual(job.output.read_bytes(), b"prior")

    def test_changed_binary_rejected(self):
        bad = self.folder / "changed.docm"
        with ZipFile(self.path) as source:
            with ZipFile(bad, "w") as output:
                for name in source.namelist():
                    output.writestr(name, b"tamper" if name.endswith(".bin") else source.read(name))
            with self.assertRaisesRegex(ValueError, "vbaProject"):
                agents.verify(source, bad, {})

    def test_cancel_before_publication(self):
        stop = threading.Event()
        job = self.job(stop_flag=stop, progress_hook=lambda label:
                       stop.set() if label == "Verify package" else None)
        self.assertEqual(job.run(), {})
        self.assertFalse(job.output.exists())

    def test_unchanged_and_numbers_need_review(self):
        self.client.translate_text = lambda texts, **kw: [
            SimpleNamespace(text=t.replace("42", "41")) for t in texts]
        result = self.job().run()
        self.assertEqual(result["status"], "review")
        self.assertEqual({i["reason"] for i in result["review"]}, {"numbers", "unchanged"})

    def test_docx_gui_integration(self):
        from docx import Document
        from translation_release.translation_ui_full import run_translation_process
        source = self.folder / "guide_DE.docx"
        doc = Document()
        doc.add_paragraph("Einleitung")
        doc.save(source)
        with patch.object(agents, "translate", return_value={"Einleitung": "Introduction"}):
            run_translation_process("offline", "FR", [source], self.folder, "None", source_lang="DE")
        self.assertEqual(Document(self.folder / "guide_FR.docx").paragraphs[0].text, "Introduction")

    def test_local_fixture_offline(self):
        source = next((ROOT / "test_suite").glob("*.docm"), None)
        if not source:
            self.skipTest("Local Word fixture unavailable")
        job = WordWorkflow(source, self.folder, "DE", "FR", client=self.client)
        result = job.run()
        self.assertTrue(result["verified"])
        self.assertGreater(result["selected"], 0)
        self.assertGreater(result["inventory"]["table"], 0)
