# Releasing YCGrid

How a version goes from `dev` to the [Releases](https://github.com/ycgrid/ycgrid/releases) page. Each
release ships two things, built from the same `ycgrid.exe`:

| File | For | Contents |
|---|---|---|
| `YCGrid-<version>.zip` | people without a Python of their own (the main distribution) | `ycgrid.exe`, its own portable Python 3.12, uv, the `yc` package, the skill, the MCP tool list, the `examples` folder (the demo with `open_demo.cmd`, `txo_market_maker` and the research and trading screens), `install.cmd` / `uninstall.cmd`, `licenses\` |
| `ycgrid-<version>-py3-none-win_amd64.whl` | people who use their own Python (`pip install` the downloaded file) | the `yc` package with `ycgrid.exe` in `yc/_bin`, the skill and the licenses; no Python ([ADR 0009](adr/0009-wheel-and-the-installing-python.md)) |

Each file gets a `.sha256` file next to it. The release is not code-signed yet (see [Code signing](#code-signing)), so
the checksums are how a user checks that a download is the one published.

## 1. Prepare the version on `dev`

1. Give the release its number ([Semantic Versioning](https://semver.org/); while it starts with 0, a minor version
   may change the Python API and the notes say how). Write it in all five places; `tests.test_core.VersionTest`
   fails while they differ:

   | File | Where |
   |---|---|
   | `VERSION` | the only line |
   | `python/yc/__init__.py` | `__version__` |
   | `vcpkg.json` | `version-string` |
   | `mcp/tools.json` | `server.version` |
   | `apps/ycgrid/ycgrid.manifest` | `assemblyIdentity version`, with a fourth part `.0` |

2. In [CHANGELOG.md](../CHANGELOG.md), rename "Unreleased" to `## <version> (<date>)` and start a new empty
   "Unreleased" above it. Write each entry for the people who use YCGrid: what they see change.
3. Run the full checks, then the boundary check over the history of the published branches:

   ```bat
   scripts\check_all.cmd
   dist_release\runtime\python\python.exe -E -s scripts\check_boundary.py --history
   ```

   On a machine with Excel, also `scripts\excel_opens_copy.py`: the copies saved as `.xlsx` open in Excel itself.

4. Commit as `Version <version>` (only the version and the changelog) on a branch, bring it into `dev` through a
   pull request, then open a pull request from `dev` to `main` and merge it once `checks` passes
   ([git-workflow.md](git-workflow.md#releasing)). `main` is never pushed to directly.

## 2. Build the files

On a developer machine:

```bat
scripts\package.cmd --with-python /silent   :: dist\YCGrid-<version>.zip and .zip.sha256
scripts\build_wheel.cmd release             :: build\wheel\ycgrid-<version>-py3-none-win_amd64.whl and .whl.sha256
```

Or push the tag (step 3) and take the files from the **release** artifact of the [build workflow](../.github/workflows/build.yml),
which builds them from a clean clone. Before publishing, unzip the zip into a folder whose path has spaces and
non-ASCII characters, start `ycgrid.exe` and open the demo; install the wheel into a new virtual environment and run
`ycgrid`.

The wheel refuses a `licenses\` folder that holds a file [THIRD-PARTY-NOTICES.md](../THIRD-PARTY-NOTICES.md) doesn't
list, so a license left by an older build can't ship. A new component goes into that table first.

## 3. Tag and publish the release

```bat
git switch main
git pull --ff-only
git tag -a v<version> -m "YCGrid <version>"
git push origin v<version>
gh release create v<version> --title "YCGrid <version>" --notes-file notes.md ^
  dist\YCGrid-<version>.zip dist\YCGrid-<version>.zip.sha256 ^
  build\wheel\ycgrid-<version>-py3-none-win_amd64.whl build\wheel\ycgrid-<version>-py3-none-win_amd64.whl.sha256
```

`notes.md` is the version's CHANGELOG section, with the install steps from the README and the SHA-256 of both files.
It starts, under its first line, with which file to download, since most people need only the zip:

```markdown
> **Which file?** Download **`YCGrid-<version>.zip`**: it has everything, its own Python included. The `.whl` file is
> only for developers who want YCGrid to run their code in a Python environment of their own (venv or conda).
```

## Code signing

`ycgrid.exe`, `install.cmd` and the zip are not signed. Windows SmartScreen may warn the first time a downloaded
`ycgrid.exe` runs ("Windows protected your PC" → **More info** → **Run anyway**), and the README says so. To remove
the warning, sign `ycgrid.exe` with a code-signing certificate in `package.cmd` before it is zipped and in the wheel;
open-source projects can get one at no cost (SignPath's program for open-source projects signs builds made by a CI
workflow such as `build.yml`).
