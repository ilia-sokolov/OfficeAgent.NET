"""Verify published links and exercise the exact example downloads."""
import json
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from urllib.parse import parse_qs, unquote, urljoin, urlsplit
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


def check_editor_link():
    page = (SITE / "editors/index.html").read_text(encoding="utf-8")
    link, = re.findall(r'href="(https://vscode\.dev/redirect\?url=[^"]+)"', page)
    uri, = parse_qs(urlsplit(link).query)["url"]
    assert uri.startswith("vscode:mcp/install?")
    config = json.loads(unquote(urlsplit(uri).query))
    assert config["name"] == "officeagent" and config["command"] == "uvx"
    assert config["args"][1:] == ["--stdio"]
    version = config["args"][0].removeprefix("officeagent-mcp==")
    for guide in ("visual-review", "managed-edit"):
        html = (SITE / guide / "index.html").read_text(encoding="utf-8")
        assert f"officeagent-mcp=={version}" in re.sub(r"<[^>]*>", "", html), guide
    assert f"officeagent-mcp=={version}" in (SITE.parents[1] / ".github/workflows/docs.yml").read_text(encoding="utf-8")
    assert f"OfficeAgent.Word@{version}" in (SITE / "examples/Review.cs").read_text()
    assert config["env"]["OfficeAgent__EphemeralConnectionId"] == "session"
    assert not any("FileSystemConnections" in key for key in config["env"])
    assert ".cursor/mcp.json" in page and "{{cursor_config}}" not in page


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
    root = SITE.parents[1]
    contract = json.loads((SITE / "library-contract.json").read_text(encoding="utf-8"))
    assert contract["protocol"]["start"] == "officeagent-mcp --bridge --contract=0.2"
    assert "calculate" in contract["operations"]
    assert contract == json.loads((root / "docs/library-contract.json").read_text(encoding="utf-8"))
    matrix = (root / "README.md").read_text(encoding="utf-8").split("## Choose by task")[1].split("\n\n[Render")[0].strip()
    assert matrix in (root / "website/pages/index.md").read_text(encoding="utf-8")
    for path in ("getting-started/index.html", "agents/index.html", "agent-integration/index.html", "llms.txt"):
        text = (SITE / path).read_text(encoding="utf-8")
        assert "OfficeAgent does not paginate or render" not in text
        if not path.startswith("getting-started"):
            assert "render_preview" in text and "render_document" in text, path
    for folder in (root, root / "plugins/officeagent", root / "plugins/officeagent-skills"):
        guidance = (folder / "skills/word-document-review/SKILL.md").read_text(encoding="utf-8")
        assert "render_preview" in guidance and "No rendering." not in guidance
    check_links()
    check_editor_link()
    run_example()
