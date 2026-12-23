"""Tests for scripts/check_deployment_definitions.py."""
from __future__ import annotations

import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

import check_deployment_definitions as check  # noqa: E402


class DeploymentDefinitionsTests(unittest.TestCase):
    def test_reads_the_pinned_image(self) -> None:
        bicep = "param name string = 'x'\nparam image string = 'ghcr.io/ilia-sokolov/officeagent-mcp:1.4.0'\n"
        self.assertEqual("1.4.0", check.image_version(bicep))

    def test_an_image_from_elsewhere_is_not_the_product(self) -> None:
        self.assertIsNone(check.image_version("param image string = 'ghcr.io/someone/else:1.4.0'\n"))
        renderer = "param rendererImage string = 'ghcr.io/ilia-sokolov/officeagent-renderer:1.5.0'\n"
        self.assertEqual("1.5.0", check.image_version(renderer, "rendererImage", check.RENDERER_IMAGE))
        self.assertIsNone(check.image_version(renderer))

    def test_reads_only_the_info_version(self) -> None:
        swagger = (
            "swagger: '2.0'\n"
            "info:\n"
            "  title: OfficeAgent\n"
            "  version: 1.4.0\n"
            "paths:\n"
            "  /:\n"
            "    version: 9.9.9\n"
        )
        self.assertEqual("1.4.0", check.connector_version(swagger))

    def test_a_version_outside_info_is_not_read(self) -> None:
        self.assertIsNone(check.connector_version("info:\n  title: x\npaths:\n  version: 1.0.0\n"))

    def test_generator_metadata_is_ignored_and_nothing_else(self) -> None:
        a = {"metadata": {"_generator": {"version": "0.46.1", "templateHash": "1"}}, "resources": [1]}
        b = {"metadata": {"_generator": {"version": "0.49.2", "templateHash": "2"}}, "resources": [1]}
        c = {"metadata": {"_generator": {"version": "0.46.1"}}, "resources": [2]}
        self.assertEqual(check.without_generator(a), check.without_generator(b))
        self.assertNotEqual(check.without_generator(a), check.without_generator(c))

    def test_the_repository_names_one_version(self) -> None:
        self.assertEqual(0, check.main(["--skip-bicep"]))


if __name__ == "__main__":
    unittest.main()
