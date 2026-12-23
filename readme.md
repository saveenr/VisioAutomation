# VisioAutomation

[![Build](https://github.com/saveenr/VisioAutomation/actions/workflows/build.yml/badge.svg)](https://github.com/saveenr/VisioAutomation/actions/workflows/build.yml)
[![NuGet](https://img.shields.io/nuget/v/VisioAutomation2010.svg)](https://www.nuget.org/packages/VisioAutomation2010/)
[![PowerShell Gallery](https://img.shields.io/powershellgallery/v/Visio.svg)](https://www.powershellgallery.com/packages/Visio)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE.txt)

A set of .NET libraries that make it easier to control [Microsoft Visio](https://www.microsoft.com/microsoft-365/visio/flowchart-software) from .NET languages. In addition to simplifying common tasks, they make it easier to build your own Visio add-ins, automation tools, and scripts.

The project ships two artifacts:

| Artifact | What it is | Install |
|---|---|---|
| [`VisioAutomation2010`](https://www.nuget.org/packages/VisioAutomation2010/) | The .NET library | `Install-Package VisioAutomation2010` |
| [`Visio`](https://www.powershellgallery.com/packages/Visio) | A PowerShell module that wraps the library | `Install-Module Visio` |

## Quick example

Each example starts Visio, creates a document, draws a rectangle and sets its text to "Hello, Visio!".

C# (using the library directly, without the scripting facade):

```csharp
using VisioAutomation.Extensions;

var app = new Microsoft.Office.Interop.Visio.Application();
app.Documents.Add(string.Empty);

var shape = app.ActivePage.DrawRectangle(new VisioAutomation.Core.Rectangle(0, 0, 4, 2));
shape.Text = "Hello, Visio!";
```

C# (using the high-level scripting facade):

```csharp
var visio  = new Microsoft.Office.Interop.Visio.Application();
var client = new VisioScripting.Client(visio);

client.Document.NewDocument();
var shape = client.Draw.DrawRectangle(VisioScripting.TargetPage.Auto,
                                      new VisioAutomation.Core.Rectangle(0, 0, 4, 2));
client.Text.SetShapeText(new VisioScripting.TargetShapes(shape), new[] { "Hello, Visio!" });
```

PowerShell:

```powershell
Import-Module Visio

New-VisioApplication
New-VisioDocument
$shape = New-VisioShape -Rectangle -BoundingBox (New-VisioRectangle 0 0 4 2)
Set-VisioText "Hello, Visio!" -Shape $shape
```

## Documentation

User guides (recommended first stop):

- [VisioAutomation user guide](https://saveenr.gitbook.io/visioautomation/) (gitbook)
- [Visio PowerShell user guide](https://saveenr.gitbook.io/visiopowershell/) (gitbook)

Developer / architecture docs in this repo:

- [`docs/OVERVIEW.md`](docs/OVERVIEW.md) — index of all developer docs
- [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md) — what each project does and how they fit together
- [`docs/BUILDING.md`](docs/BUILDING.md) — build, test, install
- [`docs/HANDOVER.md`](docs/HANDOVER.md) - verified readiness, release responsibilities, and remaining transfer decisions
- [`docs/GLOSSARY.md`](docs/GLOSSARY.md) — Visio and codebase terminology
- [`docs/ROADMAP.md`](docs/ROADMAP.md) — staged plan (Phase 1 / 2 / 3) and what shipped per phase
- [`docs/FUTURES.md`](docs/FUTURES.md) — index of the topic-split backlog of cleanup / modernization work
- [`docs/RELATED-REPOS.md`](docs/RELATED-REPOS.md) — portfolio map of the sibling Visio-related repos under the same GitHub account

Release notes:

- [NuGet CHANGELOG](NuGet/CHANGELOG.md)
- [PowerShell module CHANGELOG](VisioAutomation_2010/VisioPowerShell/CHANGELOG.md)

Per-version compatibility tables (which TFM, which Visio, which PowerShell host):

- [VisioAutomation NuGet version compatibility](https://saveenr.gitbook.io/visioautomation/reference/version-compatibility)
- [Visio PowerShell version compatibility](https://saveenr.gitbook.io/visiopowershell/developer-info/version-compatibility)

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md). Development happens on `master`.

## License

[MIT](LICENSE.txt). Copyright (c) SevenPens.
