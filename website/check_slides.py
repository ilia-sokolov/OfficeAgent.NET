"""Exercise the downloadable chart example in a disposable folder before publishing PNGs."""
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import zipfile
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
EXAMPLES = ROOT / "website/examples"
DECK = "quarterly-review.pptx"


def check():
    images = ROOT / "artifacts/slides"
    with tempfile.TemporaryDirectory() as work:
        path = Path(work)
        for file in ("review_chart.py", DECK):
            shutil.copyfile(EXAMPLES / file, path / file)
        command = [sys.executable, "review_chart.py"]
        subprocess.run(command + ["--render"], cwd=path, check=True, timeout=180,
                       env={**os.environ, "OfficeAgent__Rendering__Backend": "Local"})
        assert (path / DECK).read_bytes() == (EXAMPLES / DECK).read_bytes()
        assert (path / "before.png").read_bytes() != (path / "after.png").read_bytes()
        subprocess.run(command + ["--review"], input="APPLY\n", text=True, cwd=path,
                       check=True, timeout=90)
        with zipfile.ZipFile(path / DECK) as deck:
            chart, = [name for name in deck.namelist()
                      if "/charts/chart" in name and name.endswith(".xml")]
            values = [node.text for node in ET.fromstring(deck.read(chart)).findall(".//{*}v")]
            assert {"Q4", "52.5", "52"} <= set(values), values
        images.mkdir(parents=True, exist_ok=True)
        for name in ("before.png", "after.png"):
            shutil.copyfile(path / name, images / name)


if __name__ == "__main__":
    check()
