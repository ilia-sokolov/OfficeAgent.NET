"""Verify published links and exercise the exact example downloads."""
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from urllib.parse import unquote, urljoin, urlsplit
from xml.etree import ElementTree

SITE = Path(__file__).resolve().parents[1] / "artifacts/site"
BASE = "https://ilia-sokolov.github.io/OfficeAgent.NET/"


def check_links():
    pages = {}
    links = set()
    for path in SITE.rglob("index.html"):
        url = BASE + path.relative_to(SITE).as_posix().removesuffix("index.html")
        html = path.read_text(encoding="utf-8")
        pages[url] = set(re.findall(r'\bid="([^"]+)"', html))
        for ref in re.findall(r'<(?:a|img)\s[^>]*?(?:href|src)="([^"]+)"', html):
            target = urljoin(url, ref)
            if target.startswith(BASE):
                links.add((url, target))
    errors = []
    for url, target in sorted(links):
        dest, _, fragment = target.partition("#")
        if dest in pages:
            if fragment and unquote(fragment) not in pages[dest]:
                errors.append((url, target))
        elif not (SITE / unquote(urlsplit(dest[len(BASE):]).path)).is_file():
            errors.append((url, target))
    if errors:
        raise ValueError(f"{len(errors)} broken links, first ten: {errors[:10]}")
    print(f"Checked {len(links)} internal links on {len(pages)} pages")


def check_review(path):
    with zipfile.ZipFile(path) as doc:
        body = ElementTree.fromstring(doc.read("word/document.xml"))
        comments = ElementTree.fromstring(doc.read("word/comments.xml"))
    for name, expected in (
        ("ins", ["forty-five days", "3% above base rate"]),
        ("del", ["thirty days", "2% above base rate"]),
    ):
        assert ["".join(node.itertext()) for node in body.findall(f".//{{*}}{name}")] == expected
    assert ["".join(c.itertext()) for c in comments] == [
        "Is a twelve-month cap acceptable here, or should it be the full contract value?",
        "Can we agree on 45 days?",
    ]


def run_example():
    examples = SITE / "examples"
    check_review(examples / "reviewed.docx")
    with tempfile.TemporaryDirectory() as temp:
        for name in ("Review.cs", "services-agreement.docx"):
            shutil.copyfile(examples / name, Path(temp) / name)
        subprocess.run(["dotnet", "run", "--file", "Review.cs"], cwd=temp, check=True)
        check_review(Path(temp) / "reviewed.docx")
        source = "services-agreement.docx"
        assert (Path(temp) / source).read_bytes() == (examples / source).read_bytes()


if __name__ == "__main__":
    check_links()
    run_example()
