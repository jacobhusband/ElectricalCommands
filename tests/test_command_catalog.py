import json
import re
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


class CommandCatalogTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory(prefix="acies-command-catalog-")
        cls.addClassCleanup(cls.temp.cleanup)
        shell = shutil.which("pwsh") or shutil.which("powershell")
        if not shell:
            raise unittest.SkipTest("PowerShell is needed to run finish-bundle.ps1")
        subprocess.run([shell, "-NoProfile", "-File", str(ROOT / "finish-bundle.ps1"),
                        "-SourceRoot", cls.temp.name], check=True, capture_output=True, text=True)
        cls.catalog = json.loads((Path(cls.temp.name) / "ElectricalCommands.bundle/commands.json")
                                 .read_text(encoding="utf-8-sig"))
        cls.switchable = {c["name"] for m in cls.catalog["modules"] for c in m["commands"]}

    def test_required_workflow_entry_points_are_always_on(self):
        required = {line.strip() for line in (ROOT / "AutoCADCommands/required-commands.txt")
                    .read_text().splitlines() if line.strip() and not line.startswith("#")}
        self.assertTrue(required.issubset(set(self.catalog["alwaysOn"])))
        self.assertFalse(required & self.switchable)
        self.assertTrue({"CLEANCAD2", "ACIESCLEANJOB", "LIGHTPLANSCAN", "LIGHTPLANAPPLY",
                         "CSCHEDLOAD", "CSCHEDPLACE", "CSCHEDUPDATE"}.issubset(required))

    def test_manual_and_batch_titleblock_commands_are_separate(self):
        self.assertIn("CLEANTBLK", self.switchable)
        self.assertNotIn("CLEANTBLK", self.catalog["alwaysOn"])
        self.assertIn("CLEANTBLK2", self.catalog["alwaysOn"])
        self.assertNotIn("CLEANTBLK2", self.switchable)

    def test_removed_aliases_and_features_are_not_advertised(self):
        retired = {"TA", "TN", "TI", "SS", "SPL", "SPS", "SPN", "CLEANCAD",
                   "ADDNOTE", "ETAGOCR", "QUICKXREF", "RC", "RTCAPTURE", "RTPLACE",
                   "SUMTEXT", "SWITCHCIRCUIT", "KN-LSP", "LPSCAN", "LPAPPLY"}
        self.assertFalse(retired & (self.switchable | set(self.catalog["alwaysOn"])))
        self.assertTrue({"TEXTADD", "TEXTREPLACE", "TEXTINCREMENT", "SETSCALE", "TXT",
                         "CONTROLSCHEDULE", "DYNAMICCHECKLIST", "OPENLAYERS"}.issubset(self.switchable))

    def test_palette_buttons_dispatch_existing_commands(self):
        palette = (ROOT / "AutoCADCommands/GeneralCommands/DraftingPalette.cs").read_text()
        catalog = (ROOT / "AutoCADCommands/GeneralCommands/DraftingCommandCatalog.cs").read_text()
        targets = set(re.findall(r'RunCommand\("([^"]+)"', palette))
        targets.update(re.findall(r'Cmd\("[^"]+", "([^"]+)"', catalog))
        available = self.switchable | set(self.catalog["alwaysOn"])
        self.assertFalse(targets - available, f"Buttons dispatch missing commands: {targets - available}")


if __name__ == "__main__":
    unittest.main()
