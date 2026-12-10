import hashlib
import io
import os
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

from xlvp import CheckpointManager, XLVPClient
from xlvp.cli import main as cli_main


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


class TestCheckpointManager(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp_path = Path(self._tmp.name)
        self.cp_dir = self.tmp_path / "checkpoints"
        self.mgr = CheckpointManager(checkpoint_dir=self.cp_dir, max_history=3)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_default_root_uses_tempdir(self) -> None:
        default_mgr = CheckpointManager()
        expected = Path(tempfile.gettempdir()) / "xlvp_checkpoints"
        self.assertEqual(default_mgr.root_dir, expected)

    def test_single_and_multi_step_undo_restores_sha256(self) -> None:
        doc = self.tmp_path / "sample.docx"
        doc.write_bytes(b"v1-original")
        sha_v1 = _sha256(doc)

        with self.mgr.checkpoint(doc, label="step1"):
            doc.write_bytes(b"v2-edited")
        sha_v2 = _sha256(doc)

        with self.mgr.checkpoint(doc, label="step2"):
            doc.write_bytes(b"v3-broken")

        self.assertEqual(len(self.mgr.history(doc)), 2)

        res1 = self.mgr.undo(doc, steps=1)
        self.assertEqual(_sha256(doc), sha_v2)
        self.assertEqual(res1["sha256"], sha_v2)

        res2 = self.mgr.undo(doc, steps=1)
        self.assertEqual(_sha256(doc), sha_v1)
        self.assertEqual(res2["sha256"], sha_v1)
        self.assertEqual(self.mgr.history(doc), [])

    def test_undo_new_file_deletes_it(self) -> None:
        doc = self.tmp_path / "created.xlsx"
        self.assertFalse(doc.exists())

        with self.mgr.checkpoint(doc, label="create"):
            doc.write_bytes(b"xlsx-bytes")

        self.assertTrue(doc.exists())
        res = self.mgr.undo(doc, steps=1)
        self.assertTrue(res["deleted"])
        self.assertFalse(doc.exists())

    def test_context_manager_rollback_on_exception(self) -> None:
        doc = self.tmp_path / "rollback.docx"
        doc.write_bytes(b"safe-content")
        sha_safe = _sha256(doc)

        with self.assertRaises(RuntimeError):
            with self.mgr.checkpoint(doc, label="failing_op"):
                doc.write_bytes(b"corrupted-content")
                raise RuntimeError("boom")

        self.assertEqual(_sha256(doc), sha_safe)
        self.assertEqual(self.mgr.history(doc), [])

    def test_max_history_prunes_oldest(self) -> None:
        doc = self.tmp_path / "prune.xlsx"
        doc.write_bytes(b"v0")
        for i in range(1, 6):
            with self.mgr.checkpoint(doc, label=f"op-{i}"):
                doc.write_bytes(f"v{i}".encode("utf-8"))

        hist = self.mgr.history(doc)
        self.assertEqual(len(hist), 3)
        self.assertEqual([e["label"] for e in hist], ["op-3", "op-4", "op-5"])

    def test_relative_path_normalization(self) -> None:
        doc = self.tmp_path / "sub" / "doc.docx"
        doc.parent.mkdir(parents=True, exist_ok=True)
        doc.write_bytes(b"initial")

        cwd_before = Path.cwd()
        try:
            os.chdir(self.tmp_path)
            rel = Path("sub") / "doc.docx"
            with self.mgr.checkpoint(rel, label="rel-edit"):
                doc.write_bytes(b"updated")
        finally:
            os.chdir(cwd_before)

        self.assertEqual(len(self.mgr.history(doc)), 1)
        self.mgr.undo(doc)
        self.assertEqual(doc.read_bytes(), b"initial")

    def test_xlvp_client_execute_batch_creates_checkpoint(self) -> None:
        doc = self.tmp_path / "batch.docx"
        doc.write_bytes(b"before-batch")
        client = XLVPClient(binary_path="officecli", checkpoint_dir=self.cp_dir)

        def fake_execute(cmd_args):
            doc.write_bytes(b"after-batch")
            return "ok"

        with patch.object(client, "execute", side_effect=fake_execute):
            out = client.execute_batch(doc, [{"command": "set", "path": "/"}])

        self.assertEqual(out, "ok")
        self.assertEqual(doc.read_bytes(), b"after-batch")
        self.assertEqual(len(client.history(doc)), 1)

        client.undo(doc)
        self.assertEqual(doc.read_bytes(), b"before-batch")

    def test_cli_history_and_undo(self) -> None:
        doc = self.tmp_path / "cli.docx"
        doc.write_bytes(b"cli-v1")
        with self.mgr.checkpoint(doc, label="cli-edit"):
            doc.write_bytes(b"cli-v2")

        buf = io.StringIO()
        with redirect_stdout(buf):
            rc = cli_main(["history", str(doc), "--checkpoint-dir", str(self.cp_dir)])
        self.assertEqual(rc, 0)
        self.assertIn("cli-edit", buf.getvalue())

        buf2 = io.StringIO()
        with redirect_stdout(buf2):
            rc2 = cli_main(["undo", str(doc), "--checkpoint-dir", str(self.cp_dir)])
        self.assertEqual(rc2, 0)
        self.assertEqual(doc.read_bytes(), b"cli-v1")

    def test_corrupted_manifest_does_not_crash(self) -> None:
        doc = self.tmp_path / "corrupt.docx"
        doc.write_bytes(b"v1")
        with self.mgr.checkpoint(doc, label="ok"):
            doc.write_bytes(b"v2")

        # Corrupt manifest.json on disk
        for mf in self.cp_dir.rglob("manifest.json"):
            mf.write_text("{broken-json", encoding="utf-8")

        self.assertEqual(self.mgr.history(doc), [])
        with self.assertRaises(FileNotFoundError):
            self.mgr.undo(doc)

    def test_noop_checkpoint_is_not_recorded(self) -> None:
        doc = self.tmp_path / "noop.docx"
        doc.write_bytes(b"same-bytes")
        with self.mgr.checkpoint(doc, label="noop"):
            pass
        self.assertEqual(self.mgr.history(doc), [])


if __name__ == "__main__":
    unittest.main()
