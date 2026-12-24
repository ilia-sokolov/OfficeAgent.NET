# Releasing

## Documentation checks before publishing

- Check the release pins in the hub, C# download, editor settings and slide workflow together. Run `python website/build.py` and `python website/check.py`. Run `python website/check_slides.py` with the tools in the documentation workflow to generate both slide images before building.
- Compare the feature table with the Python README. Test default and configured MCP discovery, calculation reports and approval before replacing a sample. Confirm the storage instructions keep IDs on their connection.
- Regenerate the API and bridge contracts. Verify both startup modes, then send the exact contract and release digest to the Python maintainers.
- Run `python scripts/sync_claude_plugin.py --check`. Verify version-specific site links, search, examples, `llms.txt` and the registry against the published release. Keep private evaluation data outside release assets.

This is the reusable maintainer runbook for publishing an OfficeAgent.NET release. Create a
GitHub issue for release-specific scope, blockers, and approvals; keep this file independent
of any one version.

Publishing writes to GitHub, NuGet, the GitHub Container Registry, PyPI and the MCP Registry.
Work through the steps in order and verify each public artifact before continuing. Neither a
NuGet version nor a PyPI version can be replaced after it is published.

## Prerequisites

Everything below is either in this repository or named here; no step depends on knowledge kept
elsewhere. [Maintenance and continuity](maintenance.md) lists who holds each account today.

Tools on the maintainer's machine:

- the .NET SDK that [`global.json`](../global.json) selects (a stable 10.0 feature band at or
  above 10.0.100);
- Python 3 with the hash-pinned packages in `scripts/requirements-ci.txt` (`python -m pip install --require-hashes -r scripts/requirements-ci.txt`) for `scripts/validate_server_manifest.py`;
- `git`, and the GitHub CLI `gh` signed in to an account with the access below;
- `mcp-publisher`, the Model Context Protocol Registry CLI, for step 3;
- Docker with `buildx`, for step 4;
- the Azure CLI with Bicep (`az bicep build`), to regenerate `deploy/azure/azuredeploy.json` in
  step 0;
- [`uv`](https://docs.astral.sh/uv/), to refresh the Claude plugin's `uv.lock` once the plugin's
  hold ends (see [the Claude plugin](#the-claude-plugin-is-held)).

Access, each held by the account that owns it:

| System | What the release needs | Where it is configured |
| --- | --- | --- |
| GitHub repository `ilia-sokolov/OfficeAgent.NET` | Push tags, create releases, dispatch workflows, approve the `nuget` environment | Repository settings: collaborators and the `nuget` environment's required reviewers |
| NuGet.org account `ilia-sokolov` | Owner of every `OfficeAgent.*` package, with a Trusted Publishing policy for this repository, workflow `publish.yml` and environment `nuget` | NuGet.org account settings. The workflow logs in as `ilia-sokolov` (`NuGet/login`), so a new owner must change that `user` input and the policy together |
| GitHub Container Registry `ghcr.io/ilia-sokolov/officeagent-mcp` | Package write from the workflow's `GITHUB_TOKEN` | Package settings: this repository's Actions must keep write access (the 0.9.0 image was published this way) |
| PyPI project `officeagent-mcp` | A trusted publisher for this repository, workflow `publish-python.yml` and environment `pypi`, and approval of the `pypi` environment | PyPI project settings (Publishing) and the repository's `pypi` environment |
| PyPI project `officeagent-engine` | The same trusted publisher as `officeagent-mcp`. Before its first release it is a pending publisher, registered under the account's Publishing settings | PyPI project settings (Publishing) |
| MCP Registry namespace `io.github.ilia-sokolov` | `mcp-publisher login github` as the owner of that GitHub namespace | Derived from the GitHub account; no separate secret |

No long-lived publishing secret is stored: NuGet uses a short-lived key from Trusted Publishing,
PyPI uses trusted publishing, and GHCR uses the workflow token.

## 0. Prepare the release

Choose the version in `major.minor.patch` form. It must already be present in
[`Directory.Build.props`](../Directory.Build.props), both version fields in
[`server.json`](../server.json), and the first release heading in
[`CHANGELOG.md`](../CHANGELOG.md).

Bash:

```bash
VERSION="$(sed -n 's:.*<Version>\([^<]*\)</Version>.*:\1:p' Directory.Build.props | head -n 1)"
TAG="v${VERSION}"
printf '%s\n' "$TAG"
```

PowerShell:

```powershell
[xml]$officeAgentProps = Get-Content Directory.Build.props
$officeAgentVersion = $officeAgentProps.Project.PropertyGroup.Version |
  Where-Object { $_ } |
  Select-Object -First 1
$officeAgentTag = "v$officeAgentVersion"
$officeAgentTag
```

Then run the release build and repository checks:

```bash
dotnet build OfficeAgent.NET.sln --configuration Release
dotnet test OfficeAgent.NET.sln --no-build --configuration Release
python scripts/check_vulnerable_packages.py
python scripts/validate_docs.py
python scripts/validate_server_manifest.py
python scripts/sync_claude_plugin.py --check
python -m unittest tests/test_agent_evaluation.py tests/test_benchmark_report.py tests/test_byte_exact_fixtures.py tests/test_claude_plugin.py tests/test_package_samples.py tests/test_package_skills.py tests/test_package_standalone.py tests/test_package_wheels.py tests/test_release_evidence.py tests/test_smoke_packaged_artifacts.py tests/test_support_policy.py tests/test_verify_candidate_consumer.py tests/test_verify_quickedit_sample.py tests/test_verify_integration_kit.py -v
```

Verify the candidate as a consumer sees it, from locally packed packages. The version can be a
prerelease such as `1.0.0-rc.1`; nothing here publishes:

```bash
dotnet pack OfficeAgent.NET.sln --configuration Release -p:Version="$CANDIDATE" --output ./candidate
python scripts/smoke_packaged_artifacts.py --artifacts ./candidate --version "$CANDIDATE"
python scripts/verify_candidate_consumer.py --artifacts ./candidate --version "$CANDIDATE"
python scripts/package_samples.py --output ./candidate --version "$CANDIDATE"
python scripts/verify_quickedit_sample.py --artifacts ./candidate --version "$CANDIDATE"
python scripts/package_skills.py --output ./candidate
python scripts/verify_integration_kit.py --artifacts ./candidate --version "$CANDIDATE"
```

Then run the same checks on every platform and runtime from the pushed candidate commit. The
ordinary build packs the committed version, so it is branch evidence; only the candidate job packs
and verifies the requested version:

```bash
gh workflow run build.yml --ref "release/$VERSION" -f candidate_version="$CANDIDATE"
```

Its `candidate-packages` job covers .NET 10 on Ubuntu, Windows and macOS, and fails unless every installed assembly, `serverInfo` and `/healthz` carry exactly
`$CANDIDATE`, and the QuickEdit sample and the integration-kit recipes fail before they run unless
restore, from a fresh package cache, resolved `OfficeAgent.Abstractions`, `OfficeAgent.Core` and
`OfficeAgent.Word` at exactly `$CANDIDATE`. Record the run URL and its commit as the candidate's
installed-package evidence.

Rehearse the publish workflow itself from the same commit. A dry run builds, tests, packs,
packages the standalone server and bundles, generates the SBOMs and release manifest for the tag
the commit will become, and builds the container image. It attaches no release assets, creates
no attestations, pushes no packages and pushes no image:

```bash
gh workflow run publish.yml --ref "release/$VERSION" -f version="$VERSION" -f dry_run=true
```

The run still waits for the `nuget` environment's approval. It fails unless `$VERSION` matches
`Directory.Build.props`. The documentation check on `main` requires that version to match the
newest dated changelog heading, so make the release commit described below on a
`release/$VERSION` branch, rehearse from there, and fast-forward `main` to it once the rehearsal
passes. The run's summary lists the artifacts it built.

Update the supported-versions table in [`SECURITY.md`](../SECURITY.md#supported-versions) so its
supported row names this minor version; `tests/test_support_policy.py` fails until it does.

Move the deployment definitions to the release. `scripts/check_deployment_definitions.py`
fails the build until each names the release version and `azuredeploy.json` is rebuilt:

- `param image` in [`deploy/azure/main.bicep`](../deploy/azure/main.bicep) to
  `ghcr.io/ilia-sokolov/officeagent-mcp:$VERSION`, and `param rendererImage` to
  `ghcr.io/ilia-sokolov/officeagent-renderer:$VERSION`, which the publish workflow builds and
  pushes beside the server image;
- [`deploy/azure/azuredeploy.json`](../deploy/azure/azuredeploy.json), regenerated from it, which
  the Deploy to Azure button reads from `main`:

  ```bash
  az bicep build --file deploy/azure/main.bicep --outfile deploy/azure/azuredeploy.json
  ```

- `info.version` in both connector definitions,
  [`officeagent-oauth.swagger.yaml`](../deploy/copilot-studio/officeagent-oauth.swagger.yaml) and
  [`officeagent-apikey.swagger.yaml`](../deploy/copilot-studio/officeagent-apikey.swagger.yaml).

The button deploys the image the template names, so a deployment from it fails to pull the image
from the moment `main` carries the release commit until step 4's image is published. Keep that
window short.

Update the changelog heading from `unreleased` to the release date. Remove any temporary
prerelease notice for this version from the README, then commit those changes. The tag must
point at this final release commit.

Run the release-only validator before tagging:

```bash
python scripts/validate_release.py "$TAG"
```

```powershell
python scripts/validate_release.py $officeAgentTag
```

The validator refuses a release whose tag, package version, MCP manifest, skill metadata, or
dated changelog heading disagree.

## 1. Tag and create the GitHub release

Create and push an annotated tag from the final release commit:

```bash
git tag -a "$TAG" -m "OfficeAgent.NET $VERSION"
git push origin "$TAG"
```

```powershell
git tag -a $officeAgentTag -m "OfficeAgent.NET $officeAgentVersion"
git push origin $officeAgentTag
```

The tag fixes the source identity but does not publish a package or container by itself. Obtain
publication authorization before creating the GitHub release, which starts the single gated
publish workflow described below.

Use the matching changelog section as the GitHub release body so the two descriptions do not
drift. Extract that section into a temporary file and inspect it before publishing.

### The release summary format

The changelog section is the detailed record: everything that changed, why, and what a caller
has to do about it. A release summary is a different document with a different reader, and it
uses four sections in this order and no others:

| Section | Holds |
| --- | --- |
| Highlights | What is now possible that was not before, in the reader's terms. A few items, not an inventory |
| Reliability and compatibility | Behaviour that changed for existing callers, including anything now refused that previously succeeded, and what to do about it |
| Install | The exact pinned commands for this version |
| Documentation | Links to the pages a new reader needs, not every page that changed |

Write it in plain prose with no em dashes, pin every version-bearing link to this release's
tag rather than to a branch, and keep it shorter than the changelog section it summarises. A
summary that lists every change is a changelog with a different heading, which leaves the
reader no better off than before.

The extraction below takes the changelog section verbatim. When a summary is wanted instead,
write it against the table above and pass that file to `--notes-file`.

Bash:

```bash
awk -v version="$VERSION" '
  $0 ~ "^## " version " " { capture=1 }
  capture && $0 ~ "^## " && $0 !~ "^## " version " " { exit }
  capture { print }
' CHANGELOG.md > release-notes.md

gh release create "$TAG" \
  --title "OfficeAgent.NET $VERSION" \
  --notes-file release-notes.md
```

PowerShell:

```powershell
$officeAgentSections = (Get-Content CHANGELOG.md -Raw) -split '(?m)^## '
$officeAgentReleaseNotes = $officeAgentSections |
  Where-Object { $_.StartsWith("$officeAgentVersion ") } |
  Select-Object -First 1
"## $officeAgentReleaseNotes" | Set-Content release-notes.md

gh release create $officeAgentTag `
  --title "OfficeAgent.NET $officeAgentVersion" `
  --notes-file release-notes.md
```

Publishing the GitHub release triggers [the publish workflow](../.github/workflows/publish.yml).
That workflow checks out the release tag, validates the metadata, packs the packages, pushes
the libraries before `OfficeAgent.Mcp`, and attaches the original packages, symbol packages,
skill archives, the standalone QuickEdit sample, the self-contained MCP server archives and Claude
Desktop bundles, CycloneDX SBOMs, `release-manifest.json`, and `SHA256SUMS` to the same release. It creates GitHub build provenance and product-specific SBOM
attestations, then publishes NuGet packages and the versioned and `latest` GHCR image. It is the
only NuGet publisher. Do not publish the same NuGet version manually.

If NuGet publication succeeds but the GHCR stage fails, fix the container pipeline on `main`
without moving the release tag. Then dispatch the gated
[`publish container` workflow](../.github/workflows/publish-container.yml) for the existing
version:

```bash
gh workflow run publish-container.yml --ref main -f version="$VERSION"
```

This recovery workflow refuses malformed versions, requires the tag to have a published GitHub
release, requires that release to be the latest release, and builds from the immutable tag. It
publishes only the versioned and `latest` GHCR image plus its attestations. It never rebuilds or
pushes NuGet packages.

The publish workflow does not update the MCP Registry. Registry publication is the separate,
manual step 3 after NuGet exposes the matching `OfficeAgent.Mcp` package.

The manual workflow path is intentionally fail-closed. Dispatch it from the release tag so
GitHub's signed workflow identity and the checked-out source describe the same ref:

```bash
gh workflow run publish.yml --ref "$TAG" -f version="$VERSION"
```

Before tagging, a maintainer can exercise the evidence generator against locally packed files.
The exact source ref must still be a release tag, even during this unpublished dry run:

```bash
dotnet tool restore
python scripts/package_samples.py --output artifacts
python scripts/package_skills.py --output artifacts
python scripts/package_standalone.py --output artifacts --version "$VERSION"
python scripts/release_evidence.py sbom --version "$VERSION" --artifacts artifacts
python scripts/release_evidence.py create \
  --version "$VERSION" \
  --source-ref "refs/tags/$TAG" \
  --source-sha "$(git rev-parse HEAD)" \
  --artifacts artifacts
python scripts/release_evidence.py verify \
  --repository ilia-sokolov/OfficeAgent.NET \
  --workflow .github/workflows/publish.yml \
  --source-ref "refs/tags/$TAG" \
  --source-sha "$(git rev-parse HEAD)" \
  --artifacts artifacts
```

## 2. Verify GitHub and NuGet

Check the release-triggered workflow and wait for it to succeed:

```bash
gh run list --workflow publish.yml --limit 1
```

Download the complete release asset set and ask the release API for the authoritative attachment
list. The verifier rejects altered bytes, an unexpected repository, workflow, tag or source SHA,
a missing SBOM mapping, and missing or extra attachments:

```bash
VERIFY_DIR="verification/$TAG"
mkdir -p "$VERIFY_DIR"
gh release download "$TAG" --repo ilia-sokolov/OfficeAgent.NET --dir "$VERIFY_DIR"
gh release view "$TAG" --repo ilia-sokolov/OfficeAgent.NET \
  --json assets --jq '.assets[].name' > "$VERIFY_DIR/release-assets.txt"
SOURCE_SHA="$(git rev-list -n 1 "$TAG")"
python scripts/release_evidence.py verify \
  --repository ilia-sokolov/OfficeAgent.NET \
  --workflow .github/workflows/publish.yml \
  --source-ref "refs/tags/$TAG" \
  --source-sha "$SOURCE_SHA" \
  --release-asset-list "$VERIFY_DIR/release-assets.txt" \
  --artifacts "$VERIFY_DIR"
```

Then verify GitHub's signed provenance and SBOM claims for each downloaded product artifact.
For example:

```bash
gh attestation verify "$VERIFY_DIR/OfficeAgent.Core.$VERSION.nupkg" \
  --repo ilia-sokolov/OfficeAgent.NET \
  --signer-workflow ilia-sokolov/OfficeAgent.NET/.github/workflows/publish.yml \
  --source-ref "refs/tags/$TAG" \
  --source-digest "$SOURCE_SHA"
gh attestation verify "$VERIFY_DIR/OfficeAgent.Core.$VERSION.nupkg" \
  --repo ilia-sokolov/OfficeAgent.NET \
  --signer-workflow ilia-sokolov/OfficeAgent.NET/.github/workflows/publish.yml \
  --source-ref "refs/tags/$TAG" \
  --source-digest "$SOURCE_SHA" \
  --predicate-type https://cyclonedx.org/bom
```

Repeat both commands for every `.nupkg`, `.snupkg`, skill archive, sample archive, standalone
server archive, and `.mcpb` bundle. The manifest maps each artifact to its aggregate SBOM and, for
multi-targeted packages, one inventory per target framework. A standalone archive and the bundle
for the same runtime share one SBOM, read from the deps.json embedded in the executable: it names
the packages and the .NET runtime pack compiled into that file, and the verifier checks that both
artifacts carry the executable it describes. Missing license values mean upstream NuGet metadata did not supply them;
they are not inferred.

Every project under `src` except `Shared` is a package, fifteen in all: `OfficeAgent.Abstractions`,
`OfficeAgent.AgentFramework`, `OfficeAgent.AmazonS3`, `OfficeAgent.AzureBlob`, `OfficeAgent.Box`,
`OfficeAgent.Core`, `OfficeAgent.Excel`, `OfficeAgent.Excel.Calculation`,
`OfficeAgent.GoogleDrive`, `OfficeAgent.IManage`, `OfficeAgent.Mcp`, `OfficeAgent.PowerPoint`,
`OfficeAgent.Rendering`, `OfficeAgent.SharePoint` and `OfficeAgent.Word`. A project added under
`src` is a new package ID.

A new package ID has never been pushed, so its first push is also the first use of the Trusted
Publishing policy for it. 1.3.0 adds five: `OfficeAgent.AmazonS3`, `OfficeAgent.AzureBlob`,
`OfficeAgent.Box`, `OfficeAgent.GoogleDrive` and `OfficeAgent.IManage`. Before tagging a release
that adds one, check on NuGet.org that the Trusted Publishing policy for this repository,
`publish.yml` and environment `nuget` is active and owned by `ilia-sokolov`, and that no one else
owns the new ID. After the publish workflow, open each new package's page and confirm that it
exists, shows the release version, and lists `ilia-sokolov` as its owner.

Verify all of the following before publishing the MCP Registry entry:

- the GitHub release exists at
  [github.com/ilia-sokolov/OfficeAgent.NET/releases](https://github.com/ilia-sokolov/OfficeAgent.NET/releases);
- all fifteen packages show the new version on NuGet, the new IDs among them;
- `word-document-review.zip` contains `word-document-review/SKILL.md`;
- `officeagent-integration.zip` contains `officeagent-integration/SKILL.md`, its recipe reference, and its recipe assets;
- `quickedit-sample.zip` restores, builds, and edits its included fictional contract outside the repository;
- the `.mcpb` bundle for your machine installs in Claude Desktop and edits a document in the folder it is given;
- the release notes render correctly and their links resolve;
- the global tool installs from NuGet on a clean machine.

The `.nupkg` and `.snupkg` files attached to GitHub are the exact pre-upload build outputs covered
by `SHA256SUMS` and GitHub attestations. NuGet.org repository-signs packages during ingestion, so a
package downloaded from NuGet can have different archive bytes. Do not compare its whole-file hash
to `SHA256SUMS`. Instead, verify the registry-distributed package's repository signature and
package identity:

```bash
curl --fail --location \
  "https://api.nuget.org/v3-flatcontainer/officeagent.core/$VERSION/officeagent.core.$VERSION.nupkg" \
  --output "OfficeAgent.Core.$VERSION.nuget-org.nupkg"
dotnet nuget verify "OfficeAgent.Core.$VERSION.nuget-org.nupkg" --all
```

The repository signature proves NuGet.org distribution, not author identity. The matching GitHub
original plus its attestation establishes the workflow/source identity of the pre-upload bytes.
Checksums detect byte changes but are not signatures or authorization.

Clean-machine check:

```bash
dotnet tool install --global OfficeAgent.Mcp --version "$VERSION"
officeagent-mcp --stdio
```

Use a disposable machine, container, or user profile when the maintainer workstation already
has another version installed.

### Glama builds from the branch head

Glama's auto-release builds a new listing version for every GitHub release, but it builds
whatever commit `main` points at when it notices the release, which can be hours later, and it
refuses to pin a build to a commit it has not synced itself. Hold back other pushes to `main`
until Glama shows the new version, so its build is the release commit. Its build steps live in
the server's admin page on glama.ai, not in this repository: they install the .NET SDK that
`global.json` names (10.0 since 1.2.0) and publish `src/OfficeAgent.Mcp` with `-f net10.0`.
Update them there when the SDK or the server's target frameworks change.

### Publish the Python wheels

Once the GitHub release has its assets, publish the `officeagent-engine` platform wheels and
the `officeagent-mcp` launcher wheel to PyPI from those archives:

```bash
gh workflow run publish-python.yml --ref main -f version="$VERSION" -f publish=true
```

The workflow checks every standalone archive against `SHA256SUMS` and its build attestation,
builds one engine wheel per platform and the launcher wheel, installs the launcher with its
pinned engine and runs the server and the library bridge through it on Linux, Windows and
macOS, and only then uploads through PyPI trusted publishing, the engine before the launcher.
It waits for the
`pypi` environment's approval. Run it with `publish=false` first to build and test without
uploading. PyPI never accepts the same version twice, so a published wheel cannot be replaced;
fix a broken one in the next release.

Then check that [pypi.org/project/officeagent-engine](https://pypi.org/project/officeagent-engine/)
shows the release version with one wheel per platform,
[pypi.org/project/officeagent-mcp](https://pypi.org/project/officeagent-mcp/) shows it with one
wheel for every platform, and that
`uvx officeagent-mcp@$VERSION --stdio` starts the server on a machine without .NET.

### The Claude plugin is held

The Claude plugin in `plugins/officeagent` is not listed in Anthropic's plugin directory.
Submission is held until Anthropic grants the publisher Verified organization status, and the
plugin stays unlisted until then. While the hold lasts, skip this step: do not move the
plugin's version and do not submit it. No release check ties the plugin's version to the
release; `tests/test_claude_plugin.py` only holds `plugin.json`, `pyproject.toml` and `uv.lock`
to the same version.

When the hold ends, and once PyPI serves the new `officeagent-mcp`, move the plugin to it: set
`version` in `plugins/officeagent/.claude-plugin/plugin.json`, and `version` and the
`officeagent-mcp==` pin in `plugins/officeagent/pyproject.toml`, to the release version. Run
`uv lock` in `plugins/officeagent` to refresh `uv.lock`, run
`python scripts/sync_claude_plugin.py`, and commit. The plugin starts the server with
`uv run --project ${CLAUDE_PLUGIN_ROOT} --locked --isolated officeagent-mcp --stdio`, so it runs
exactly the version and wheel hashes in the lock rather than a bare `uvx` package. Then submit
that commit to the directory.

The hold leaves `plugins/officeagent-skills` available for directory submission. This
variant contains instructions, a manifest, a license and an icon. Keep setup commands,
package manager names, settings files and shell variables out of all text, including
the README and manifest. Keep web links in the top-level README and manifest link fields.
Keep executable recipes and configuration guides in the full plugin.

The integration and requirements skills in this variant are maintained by hand. Check
both when changing supported workflows. The sync script shares the Word review skill
with a local guidance paragraph specific to the directory.

Set the skills-only manifest version to the release version. Run
`python scripts/sync_claude_plugin.py`, inspect the diff and run
`python scripts/sync_claude_plugin.py --check` before committing. The local checks catch
known examples from directory feedback. Anthropic makes the final decision on submission.

## 3. Publish the MCP Registry entry

Publish only after NuGet exposes the matching `OfficeAgent.Mcp` version, because the registry
validates that the package exists.

The Claude Desktop bundles and the container image can be listed beside the NuGet tool once the
release exists. A bundle entry (`"registryType": "mcpb"`) names its release download URL and
must carry that file's `fileSha256`, taken from the release's `SHA256SUMS`; clients check it
before installing. A container entry (`"registryType": "oci"`) names
`ghcr.io/ilia-sokolov/officeagent-mcp:<version>`, which the registry accepts because the image
carries the `io.modelcontextprotocol.server.name` label. Add those entries, run
`python scripts/validate_server_manifest.py --checksums path/to/SHA256SUMS` against the
published release file, and commit the updates before publishing. A schema check alone
cannot detect hashes copied from a different build.

After merging the verified manifest, run **Publish MCP Registry entry** from
`main` with the release version without its leading `v`. The workflow compares
the release checksums, publishes using GitHub OIDC and checks the public version.
It only runs when started manually. For local publication use the commands below.

```bash
mcp-publisher login github
mcp-publisher publish
```

Verify the public registry response and confirm that its version, package version,
description, configuration requirements, and repository URL match
[`server.json`](../server.json):

```text
https://registry.modelcontextprotocol.io/v0.1/servers/io.github.ilia-sokolov%2Fofficeagent/versions/latest
```

Run the post-release alignment check. It fails unless the latest GitHub release, NuGet package,
and MCP Registry entry all expose the requested version:

```bash
python scripts/check_distribution.py --version "$VERSION"
```

```powershell
python scripts/check_distribution.py --version $officeAgentVersion
```

The scheduled `distribution` workflow repeats this check weekly against the latest GitHub
release so later registry drift remains visible.

Do not announce the release while the registry still resolves to an older version.

## 4. Verify the container image

The gated publish workflow builds the container only after release validation and NuGet upload.
BuildKit publishes an in-registry SBOM and maximum-mode provenance for the immutable image digest,
and GitHub records a separate signed build attestation. Verify the version tag by digest, never
through the mutable `latest` tag:

```bash
IMAGE="ghcr.io/ilia-sokolov/officeagent-mcp:$VERSION"
docker buildx imagetools inspect "$IMAGE"
docker buildx imagetools inspect "$IMAGE" --format '{{ json .SBOM }}'
docker buildx imagetools inspect "$IMAGE" --format '{{ json .Provenance }}'
gh attestation verify "oci://$IMAGE" \
  --repo ilia-sokolov/OfficeAgent.NET \
  --signer-workflow ilia-sokolov/OfficeAgent.NET/.github/workflows/publish.yml \
  --source-ref "refs/tags/$TAG" \
  --source-digest "$SOURCE_SHA"
```

The normal signer is `publish.yml` at the release tag. When the gated container recovery
workflow was required, verify against `publish-container.yml` at the exact `main` commit that
dispatched the recovery, and confirm the image label `org.opencontainers.image.revision` equals
the release tag commit. The recovery workflow itself checks out and validates that immutable tag
before building.

## 5. Check repository discovery metadata

GitHub topics and the homepage are persistent repository settings rather than release
artifacts. Check them on every release because new capabilities may require updated discovery
terms.

```bash
gh api repos/ilia-sokolov/OfficeAgent.NET --jq '{description, homepage, topics}'
```

The description should state the broad outcome and the distinctive reliability property.
Topics should stay aligned with the package tags in
[`Directory.Build.props`](../Directory.Build.props). Suitable topics include `mcp`,
`model-context-protocol`, `openxml`, `docx`, `pptx`, `xlsx`, `word`, `powerpoint`, `excel`, `dotnet`, `csharp`,
`ai-agents`, `tracked-changes`, and `document-automation`.

Update settings when necessary:

```bash
gh repo edit ilia-sokolov/OfficeAgent.NET \
  --homepage "https://www.nuget.org/packages/OfficeAgent.Mcp" \
  --description "Structured Word, PowerPoint, and Excel automation for .NET and coding agents"
```

Add or remove topics deliberately rather than appending the full list on every release.

## 6. Validate adoption and announce

Run the [representative adoption trials](adoption-validation.md) against the published
artifacts. Record failures by workflow and fix repeated installation or documentation
problems before broad promotion.

Lead announcements with the broad outcome: coding agents and .NET applications can create
and edit Word documents and PowerPoint decks through structured, validated operations. Use
one concrete proof point for the intended audience:

- coding-agent users: create or update a document or deck through MCP;
- document-review users: preserve comments and native tracked changes in the sample contract;
- .NET users: run a typed plan without an MCP client or language model;
- enterprise users: show the relevant filesystem, SharePoint, or hosted integration boundary.

Link to the shortest relevant guide and to an output file the reader can verify in Word or
PowerPoint. Rotate proof points across releases so one workflow does not define the apparent
scope of the project.

## 7. Close the release

Complete the release issue with links to:

- the final commit and tag;
- the GitHub release and publish workflow;
- the NuGet packages, including any new package IDs;
- the PyPI release and its `publish python` workflow run;
- the MCP Registry version;
- whether the Claude plugin was moved and submitted, or is still held;
- clean-machine verification evidence;
- adoption results and known limitations carried into the next release.

Delete the local `release-notes.md` file if it was created only for publication. Add newly
discovered release problems to this runbook when they apply to future releases; keep
version-specific notes in the release issue.

## Distribution gaps outside the release

The `word-document-review` and `officeagent-integration` skills are packaged as GitHub release
assets, but they are not automatically installed into agent skill directories. If a broadly
used skill registry or installer becomes available, treat submission there as a separate
distribution task.

The Claude plugin is not in Anthropic's plugin directory: its submission is held until Anthropic
grants Verified organization status (see [the Claude plugin](#the-claude-plugin-is-held)).

`glama.json` contains repository metadata and does not normally need a version update.
