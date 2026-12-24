"""Build the hub and searchable, isolated release manuals from Git tags."""
import io
import logging
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path

import yaml
from mkdocs.commands.build import build
from mkdocs.config import load_config

from editor_config import editor_settings

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
OUTPUT = ROOT / "artifacts/site"
VERSIONS = ("1.5.0", "1.4.1", "1.4.0")
SAMPLE = "samples/documents/services-agreement.docx"


def git(*args):
    return subprocess.check_output(["git", *args], cwd=ROOT)


def slug(title, separator):
    return re.sub(r"[^\w\- ]", "", title.lower()).replace(" ", separator)


def manual(folder, tag, repo, hub):
    files = set(git("ls-tree", "-r", "--name-only", tag).decode().splitlines())

    def link(match):
        path = match[1]
        kind = "blob" if path in files else "tree"
        return f"]({repo}/{kind}/{tag}/{path}"

    archive = git("-c", "core.autocrlf=false", "archive", "--format=zip", tag, "docs", SAMPLE)
    with zipfile.ZipFile(io.BytesIO(archive)) as source:
        for name in source.namelist():
            if name == SAMPLE or name.endswith("/"):
                continue
            path = folder / Path(name).name
            # Preserve the tagged content in the archive and link to corrections on the hub.
            errata = {"getting-started.md", "library-bridge.md", "library-contract.json",
                      "maintenance.md", "agent-integration.md", "excel.md"}
            if hub and tag == "v1.5.0" and path.name in errata:
                data = (ROOT / "docs" / path.name).read_bytes().replace(b"\r\n", b"\n")
            else:
                data = source.read(name)
            if path.suffix != ".md":
                path.write_bytes(data)
                continue
            text = data.decode("utf-8-sig").replace("\r\n", "\n")
            if not hub and tag == "v1.5.0" and path.name in errata:
                page = path.stem
                note = f"> Archived manual. [Read the corrected guide](https://ilia-sokolov.github.io/OfficeAgent.NET/{page}/)."
                text = text.replace("\n", "\n\n" + note + "\n", 1)
            text = re.sub(r"\]\(\.\./([^#)\s]+)", link, text)
            text = re.sub(r"^> \[!(\w+)\]", lambda m: "> **" + m[1].title() + "**", text, flags=re.M)
            if path.name == "README.md":
                path = folder / ("guide.md" if hub else "index.md")
            text = text.replace("](README.md", "](guide.md" if hub else "](index.md")
            path.write_text(text, encoding="utf-8")
        if hub:
            examples = folder / "examples"
            shutil.copytree(HERE / "examples", examples)
            (examples / Path(SAMPLE).name).write_bytes(source.read(SAMPLE))


def render(version, hub=False):
    config = yaml.safe_load((HERE / "mkdocs.yml").read_text(encoding="utf-8"))
    tag = "v" + version
    base = config["site_url"]
    destination = OUTPUT if hub else OUTPUT / tag
    with tempfile.TemporaryDirectory() as temp:
        folder = Path(temp) / "docs"
        folder.mkdir()
        manual(folder, tag, config["repo_url"], hub)
        shutil.copyfile(HERE / "styles.css", folder / "styles.css")
        if hub:
            code = (folder / "examples/Review.cs").read_text(encoding="utf-8")
            if f"OfficeAgent.Word@{version}" not in code or f"OfficeAgent.Core@{version}" not in code:
                raise ValueError("Update Review.cs to match the current release")
            versions = "\n".join(
                f"- [Manual {v}]({base}v{v}/) · [Release notes]({config['repo_url']}/releases/tag/v{v})"
                for v in VERSIONS
            )
            editor = editor_settings(version)
            images = ROOT / "artifacts/slides"
            gallery = ""
            if images.is_dir():
                for label in ("before", "after"):
                    name = f"{label}.png"
                    shutil.copyfile(images / name, folder / "examples" / name)
                    gallery += f"![Quarterly revenue {label} adding Q4](examples/{name})\n\n"
            for page in (HERE / "pages").glob("*.md"):
                text = page.read_text(encoding="utf-8").replace("{{version}}", version)
                text = text.replace("{{review}}", code.strip()).replace("{{manuals}}", versions)
                text = text.replace("{{slide_images}}", gallery)
                for key, value in editor.items():
                    text = text.replace("{{" + key + "}}", value)
                (folder / page.name).write_text(text, encoding="utf-8")
            index = (ROOT / "llms.txt").read_text(encoding="utf-8")
            index = index.replace("/OfficeAgent.NET/main/", f"/OfficeAgent.NET/{tag}/")
            for name in ("library-contract.json", "library-bridge.md", "getting-started.md", "agent-integration.md"):
                dest = name if name.endswith(".json") else name[:-3] + "/"
                index = index.replace(f"https://raw.githubusercontent.com/ilia-sokolov/OfficeAgent.NET/{tag}/docs/{name}", base + dest)
            (folder / "llms.txt").write_text(index, encoding="utf-8")
        else:
            config["site_name"] = f"OfficeAgent.NET {version}"
            config["site_url"] = base + tag + "/"
            sections = [item for item in config["nav"] if isinstance(next(iter(item.values())), list)]
            sections[0]["Learn"] = [item for item in sections[0]["Learn"] if "guide.md" not in item.values()]
            config["nav"] = [{"OfficeAgent hub ↗": base}, {f"Manual {version}": "index.md"}, *sections]
        settings = Path(temp) / "mkdocs.yml"
        settings.write_text(yaml.safe_dump(config, sort_keys=False), encoding="utf-8")
        cfg = load_config(config_file=str(settings), site_dir=str(destination), strict=True)
        cfg.mdx_configs["toc"]["slugify"] = slug
        build(cfg)
        guide = destination / ("guide/index.html" if hub else "index.html")
        if "<table>" not in guide.read_text(encoding="utf-8"):
            raise ValueError(f"{tag} guide tables did not render")


if __name__ == "__main__":
    logging.basicConfig(level=logging.WARNING)
    render(VERSIONS[0], hub=True)
    for release in VERSIONS:
        render(release)
    print(f"Built {OUTPUT} with {len(VERSIONS)} manuals")
