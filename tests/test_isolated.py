#!/usr/bin/env python3
"""The scripts must also start with "python -I", which hides their own folder — run: python3 tests/test_isolated.py"""
import os
import subprocess
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from workspace import SCRIPTS  # noqa: E402


class IsolatedMode(unittest.TestCase):
    def test_every_command_starts_in_isolated_mode(self):
        for name in ("docx_cite.py", "verify_docx.py", "preview.py", "rulebook.py", "review.py"):
            with self.subTest(script=name):
                done = subprocess.run([sys.executable, "-I", os.path.join(SCRIPTS, name), "--help"],
                                      capture_output=True, text=True, encoding="utf-8")
                self.assertNotIn("ModuleNotFoundError", done.stderr)


if __name__ == "__main__":
    unittest.main()
