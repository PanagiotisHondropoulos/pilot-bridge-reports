"""Influence lines where Globiled's OneDrive sync is not installed."""
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import mock

import influence_lines


class NoOneDriveSync(unittest.TestCase):
    def test_bridges_api_is_used(self):
        with TemporaryDirectory() as tmp, \
                mock.patch.object(influence_lines, "SOURCE_SYNC", Path(tmp) / "missing" / "daily_sync.py"):
            result = influence_lines.stage_onedrive_influence_lines(["ΗΠΕ_004_ΚΟΝ", "ΚΡ_001_ΠΕΡ"], Path(tmp))
        self.assertEqual(result, {"ΗΠΕ_004_ΚΟΝ": None, "ΚΡ_001_ΠΕΡ": None})


if __name__ == "__main__":
    unittest.main()
