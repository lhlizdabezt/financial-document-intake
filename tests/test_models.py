"""Exercise model setup without downloading anything during tests."""

import hashlib
import io
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from tools import install_ocr_models as setup


class ModelTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.directory = Path(temporary.name)
        contents = {"LICENSE": b"test", "eng.traineddata": b"example"}
        hashes = {name: hashlib.sha256(data).hexdigest() for name, data in contents.items()}
        self.enterContext(patch.object(setup, "SHA256", hashes))
        self.download = self.enterContext(patch.object(setup, "urlopen"))
        self.download.side_effect = [io.BytesIO(data) for data in contents.values()]

    def test_repeated_setup_uses_verified_local_files(self):
        setup.install(self.directory)
        self.assertEqual(self.download.call_count, 2)
        self.download.reset_mock()
        setup.install(self.directory)
        self.download.assert_not_called()

    def test_unknown_local_model_is_preserved(self):
        path = self.directory / "eng.traineddata"
        path.write_bytes(b"another model")
        with self.assertRaises(ValueError):
            setup.install(self.directory)
        self.assertEqual(path.read_bytes(), b"another model")
        self.download.assert_not_called()

    def test_incomplete_download_leaves_no_partial_install(self):
        self.download.side_effect = [io.BytesIO(b"test"), io.BytesIO(b"truncated")]
        with self.assertRaises(ValueError):
            setup.install(self.directory)
        self.assertEqual(list(self.directory.iterdir()), [])
