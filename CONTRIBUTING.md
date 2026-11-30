# Contributing

Thanks for helping.

## Building and testing

Building this repository needs the .NET 11 SDK, and running all its tests needs the .NET 10 and .NET 8 runtimes and, on Windows, .NET Framework 4.8. Before opening a pull request:

```bash
dotnet build E2e4.OpenXml.Wrappers.slnx
dotnet test E2e4.OpenXml.Wrappers.slnx
dotnet format E2e4.OpenXml.Wrappers.slnx --verify-no-changes
```

- The build must have zero warnings (`CI=true` makes warnings errors, as in CI).
- Follow `.editorconfig` and the conventions in [CLAUDE.md](CLAUDE.md): explicit types, 0-based indexes, a test class named `<Class>Test` for each wrapper.
- New behaviour needs tests. If it writes new XML, keep the schema element order and make sure the result passes `DocumentIntegrity` and opens in Word. Where Word itself would write the markup, compare with what Word writes: add a scenario to the Word reference harness (`tools/WordReference/README.md`) and regenerate the snapshots on a machine with Word.
- New examples go in `samples/OpenXml.Wrappers.Samples` and in `Examples.All`; the samples test validates them.
- Update the user guide in `docs/` and `CHANGELOG.md` for any change to the public API, and the overview in `README.md` (it is also the package page on nuget.org) when a new area is added.

## Layout

| Path | Contents |
| --- | --- |
| `OpenXml.Wrappers/Word` | The wrappers, their collections and the internal `OpenXmlExtensions` tree-walking helpers |
| `OpenXml.Wrappers/Helpers` | Unit conversion helpers |
| `OpenXml.Wrappers.Test` | xUnit tests and the fixture documents in `TestFiles` |
| `samples/OpenXml.Wrappers.Samples` | The 21 runnable examples (listed in [docs/examples.md](docs/examples.md)) |
| `docs` | The user guide, and design notes |
| `tools/WordReference` | The Word reference harness |
| `assets` | The icon (`icon.svg`, and `icon.png` used for the NuGet package) |

See [CLAUDE.md](CLAUDE.md) for architecture notes and conventions.

## Releasing (maintainer only)

The version has one source: `<Version>` in `OpenXml.Wrappers/OpenXml.Wrappers.csproj`. The package version, `AssemblyVersion`, `FileVersion` and the release tag all follow it, and `eng/Check-Version.ps1` fails CI or the publish run when they disagree.

1. In a pull request, set `<Version>` (a prerelease is written `1.2.0-preview.1`) and rename `## [Unreleased]` in `CHANGELOG.md` to `## [<Version>] - <date>`. Run `pwsh eng/Check-Version.ps1` locally if you like.
2. After it is merged, tag the merge commit `v<Version>` and push the tag. `publish.yml` runs CodeQL on the tagged code, and stops if it finds anything. Then, after approval in the `nuget` environment, it checks the tag against `<Version>`, checks the version is not on nuget.org yet, tests, packs and pushes.

CodeQL runs only there (`codeql.yml` is called by `publish.yml`), not on pull requests, on `main` or on a schedule. A finding means a fix and a new commit to tag; nothing has reached nuget.org at that point.

nuget.org cannot delete a version, only unlist it, so only the maintainer pushes release tags.
