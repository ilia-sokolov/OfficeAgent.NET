# OfficeAgent documentation site

The [hub](https://ilia-sokolov.github.io/OfficeAgent.NET/) combines the introductory pages here with manuals from release tags. Edit the working manual in the repository’s `docs` folder. A manual change reaches the site when that version is promoted. Python guides live in [officeagent-python](https://github.com/ilia-sokolov/officeagent-python).

## Preview locally

Use a checkout with release tags, Python 3.12 in a virtual environment and the .NET 10 SDK. From the repository root, run the following commands.

```sh
git fetch --tags
python -m pip install -r website/requirements.txt
python website/build.py
python website/check.py
python -m http.server 8000 --bind 127.0.0.1 --directory artifacts/site
```

Open http://127.0.0.1:8000/. The version picker and links back from archived manuals use the published URLs. The build recreates `artifacts/site`. The check runs the downloadable script in a temporary directory, restores NuGet packages and verifies the Word revisions and comments in both the fresh output and the download.

## Promote a release

1. Confirm the Git tag and published packages are available. Prepend the version in `build.py` and update both package pins in `examples/Review.cs`. Keep older entries for pinned links.
2. Run the script in an empty directory with the tagged `samples/documents/services-agreement.docx`. Compare the output in Word with **All Markup** enabled. Refresh `examples/reviewed.docx` and the Word excerpt in `examples/payment.png` if the result changes. Use only the fictional sample.
3. Review the CLI and MCP examples against the published tool, the `llms.txt` links, and the navigation in `mkdocs.yml`. Build and check the hub and archived manuals. Test the links to the Python site.
4. The Documentation workflow builds on pull requests. Only main can deploy through GitHub Pages. After deployment, check the landing page, downloads, search, archive and machine-readable index.

The site workflow does not publish packages.
