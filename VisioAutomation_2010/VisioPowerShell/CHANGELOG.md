# Changelog — Visio PowerShell module

All notable changes to the [`Visio`](https://www.powershellgallery.com/packages/Visio) PowerShell module are documented here.

For the bundled .NET library's release history see [`NuGet/CHANGELOG.md`](../../NuGet/CHANGELOG.md).

For a per-version table of supported PowerShell editions, target frameworks, and Visio baselines see the [Version compatibility](https://saveenr.gitbook.io/visiopowershell/developer-info/version-compatibility) reference page on the user-facing gitbook.

The format follows [Keep a Changelog 1.1.0](https://keepachangelog.com/en/1.1.0/) and the module follows [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

> **Contributors:** when a change affects what consumers of this module see (cmdlets added/changed/removed, parameter changes, behavior changes, minimum supported PowerShell or .NET Framework version), add an entry under `[Unreleased]`. Pure internal/build/docs changes don't need to appear here.

## [Unreleased]

## [5.2.0] - 2026-12-22

A minor release. `Open-VisioDocument` gains an `-Original` switch, `Get-VisioShapeCells` and `Get-VisioPageCells` accept wildcards, `-Verbose` works on every cmdlet, and `Copy-VisioPage` and `Format-VisioWindow` are fixed. No cmdlet or parameter is removed or renamed.

**Check these two changes before you upgrade** (details are under Changed):

- `-Shape` on `Copy-`, `Join-`, `Export-` and `Format-VisioShape` now acts only on the shapes you pass, not also on shapes that were already selected.
- The module folder no longer contains `System.Management.Automation.dll`. This matters only if a script or build refers to that file.

### Added
- `DataTableModel` has optional `ColumnWidths` and `RowHeights` properties, so `Out-VisioApplication` can draw a data table with a different size for each column and row (`$model.ColumnWidths = 2, 1.5`). Leave them unset and tables are drawn as before. ([#223](https://github.com/saveenr/VisioAutomation/issues/223))
- `Open-VisioDocument -Original` opens the file itself, so `Save-VisioDocument` saves back to it. Without the switch the cmdlet still opens a drawing as an unsaved copy and never changes the file, as before. ([#317](https://github.com/saveenr/VisioAutomation/issues/317))

### Fixed
- `Get-VisioShapeCells -Cell` and `Get-VisioPageCells -Cell` now accept wildcards, as the `Get-VisioShapeCells` page documented: `Get-VisioShapeCells -Cell "Char*"` returns every cell whose name starts with `Char`. Every pattern used to fail with "Invalid cell names". A name or pattern that matches no cell still fails with that error. The `Get-VisioPageCells` message is now a plain sentence; its text and parameter name were swapped.
- `Format-VisioWindow` can now set the window rectangle on its own. `Format-VisioWindow -Width 900 -Height 700` (and `-X`, `-Y`) used to fail with "Parameter set cannot be resolved" because every parameter set required a zoom parameter; there is now a rectangle-only parameter set, which is the default. `-X` and `-Y` on their own used to be ignored and now move the window. In the zoom forms the rectangle values come after the zoom parameter by position (`Format-VisioWindow Page 700 500`), as the cmdlet page documents; `-Width` previously lost its position to the zoom parameter and was missing from `Get-Command Format-VisioWindow -Syntax`. Bare numbers are never taken as a window size (`Format-VisioWindow 900 700` still fails), and `Format-VisioWindow` with no arguments now does nothing instead of failing. ([#290](https://github.com/saveenr/VisioAutomation/issues/290))
- `-Verbose`, `-WarningAction` and `-WarningVariable` now work on every cmdlet. Many messages used to follow the settings of the first cmdlet run in the session: `Test-VisioDocument -Verbose` showed none of them unless that first cmdlet also had `-Verbose`, and if it did, every later cmdlet showed them. Scripts may now see verbose messages and warnings they asked for but did not get before. ([#315](https://github.com/saveenr/VisioAutomation/issues/315))
- `Copy-VisioPage` now works for a page that is not in the active document, including `-ToDocument` with a newly created document. It used to fail and leave an extra page behind. With `-ToDocument` the active document and page stay as they were; without it the new page becomes the active page, as before. ([#316](https://github.com/saveenr/VisioAutomation/issues/316))
- `Test-VisioDocument` returns `False` when no Visio application is attached. `Undo-VisioApplication`, `Redo-VisioApplication` and other cmdlets that need an application now fail with "No Visio Application available". All of them used to fail with "Object reference not set to an instance of an object." ([#318](https://github.com/saveenr/VisioAutomation/issues/318))
- `Open-VisioDocument` now looks for a drawing with a relative path in the current PowerShell location. It used to look in the folder PowerShell was started in, which is now used only when the file is not in the current location. ([#317](https://github.com/saveenr/VisioAutomation/issues/317))

### Changed
- The bundled VisioAutomation library is updated to 5.1.0 (see the [NuGet changelog](../../NuGet/CHANGELOG.md)).
- `Out-VisioApplication -Verbose` now reports progress for grids, data tables and XML models, as it already did for org charts and directed graphs. A `DataTableModel` without a `DataTable`, or an `XmlModel` without an `XmlDocument`, now fails with a message that says what is missing instead of a null reference error. ([#223](https://github.com/saveenr/VisioAutomation/issues/223))
- The module folder and release zip no longer contain a reference-only `System.Management.Automation.dll`. It was a build artifact that did nothing at runtime (Windows PowerShell uses its own copy). No cmdlet is affected, and `Import-Module Visio` works as before. ([#283](https://github.com/saveenr/VisioAutomation/issues/283))
  - If a script explicitly loaded the old path (`Add-Type -Path` or `[Reflection.Assembly]::LoadFrom` on the module folder's `System.Management.Automation.dll`), remove that call, or use `[System.Management.Automation.PSObject].Assembly` to get the running host's assembly. The load now fails with a file-not-found error.
  - If a build compiled against the old path (for example `csc /r:<module folder>\System.Management.Automation.dll`), reference PowerShell's assemblies from your own build instead. For Windows PowerShell 5.1 the matching compile reference is the NuGet package `Microsoft.PowerShell.3.ReferenceAssemblies` 1.0.0 (add `<ExcludeAssets>runtime</ExcludeAssets>`; PowerShell supplies the implementation at runtime). The old file was byte-identical to that package's assembly.
- `Out-VisioApplication` with a directed graph document now uses the document's own connector styling when it has one (`DirectedGraphDocument.Styling`, set by `connectormaster` and `connectorstencil` on `<documentoptions>` in directed graph XML), instead of the `-DirectedGraphStyling` value or the default. A document that sets neither behaves exactly as before. ([#301](https://github.com/saveenr/VisioAutomation/issues/301))
- **`-Shape` on `Copy-`, `Join-`, `Export-` and `Format-VisioShape` now acts only on the shapes you pass,** as documented. It used to include any shapes that were already selected, and drawing a shape selects it, so `Join-VisioShape -Shape $a, $b` could group three shapes. If a script relied on the extra shapes, pass them in `-Shape` too. Without `-Shape` these cmdlets use the current selection, as before. ([#314](https://github.com/saveenr/VisioAutomation/issues/314))

## [5.1.0] - 2026-11-20

A minor release. `Out-VisioApplication` gains a `-DirectedGraphStyling` parameter, and `-OrgChart` no longer needs an open document. The module bundles VisioAutomation 5.0.0. No cmdlet is removed or renamed.

### Added
- `Out-VisioApplication -DirectedGraphStyling` lets you choose how a directed graph is styled. It takes a `VisioAutomation.Models.Layouts.DirectedGraph.DirectedGraphStyling` object (set its `EdgeMasterName` and `EdgeStencilName` to change the connector) and applies only when you draw a directed graph; passing it with any other model is a parameter binding error. If you leave it out, the default styling is used, exactly as before. Previously PowerShell could not change the styling at all.

### Changed
- The bundled VisioAutomation library is updated to 5.0.0 (see the [NuGet changelog](../../NuGet/CHANGELOG.md)). It removes the Box layout, the form page model and `Client.Developer`, none of which any cmdlet used, and renames the `Client.Model` draw methods; no cmdlet is affected beyond the two changes below.
- `Out-VisioApplication -OrgChart` no longer needs an open document and page. It needs only an attached Visio application, like `-DirectedGraphDocument`. Before, it failed with an error when nothing was open (the library looked for an active page and found none), even though the chart is always drawn in a new document. The cmdlet's parameters are unchanged. (The library method behind it is renamed `Client.Model.DrawOrgChartDocument`; see the [NuGet changelog](../../NuGet/CHANGELOG.md).)

## [5.0.0] - 2026-11-01

A major release. The minimum .NET Framework runtime rises from 4.5.2 to 4.7.2, validation failures in eight cmdlets now stop the cmdlet reliably, and the module bundles VisioAutomation 4.0.0.

### Changed
- The bundled VisioAutomation library is updated to 4.0.0 (see the [NuGet changelog](../../NuGet/CHANGELOG.md)); the only change in it is the .NET Framework 4.7.2 minimum.
- Validation failures now use PowerShell's terminating-error mechanism (`ThrowTerminatingError`) instead of a raw `throw`, so they always stop the cmdlet regardless of `$ErrorActionPreference` and carry a stable `FullyQualifiedErrorId` and `ErrorCategory` (for example `VisioAutomation.NewVisioShape.PolylineNeeds2Points`). Affected cmdlets: `New-VisioShape`, `Export-VisioShape`, `Import-VisioModel`, `Out-VisioApplication`, `New-VisioPage`, `Set-VisioCustomProperty`, `Get-VisioPageCells` and `Get-VisioShapeCells`. The original exception is kept as the error record's `Exception`, so catching by type still works. Previously, without `$ErrorActionPreference = 'Stop'`, these errors were written to the error stream and the script continued. Closes [#191](https://github.com/saveenr/VisioAutomation/issues/191).
- **Breaking: the minimum .NET Framework runtime is now 4.7.2** (was 4.5.2). `VisioPS.dll` and the bundled libraries target `net472`. PowerShell 5.1 on a machine with .NET Framework 4.5.2 through 4.7.1 will fail to load the module until .NET Framework 4.7.2 is installed; 4.7.2 is built in to Windows 10 1809 / Windows Server 2019 and later. Closes [#174](https://github.com/saveenr/VisioAutomation/issues/174).

## [4.8.0] - 2026-10-01

A minor release. It adds `Get-VisioPage -Index`, changes two behaviors (`Get-VisioPage -ID` is now a real page ID, and `New-VisioDocument -Template` creates the document from the template), fixes two cmdlets that failed or ignored parameters (`Format-VisioPage -Width` / `-Height`, and the boolean and sort-key parameters of `New-VisioHyperlink`), and bundles the updated VisioAutomation 3.2.0 library.

### Added
- `Get-VisioPage -Index <int[]>` returns the pages at those **1-based positions** in the document (the first page is 1, matching Visio's own page numbering and `Page.Index`). It has its own parameter set, `pagebyindex`, so it cannot be combined with `-ID`, `-Name` or `-ActivePage`.

### Changed
- The bundled VisioAutomation library is updated to 3.2.0 (see the [NuGet changelog](../../NuGet/CHANGELOG.md)). For scripts that build models with `New-Object` or pipe them to `Out-VisioApplication`: the directed graph XML format accepts more options (document options, shape sizes, hyperlinks, cells, typed custom properties, per-connector options); `-DataTableModel` honors cell sizes and draws on the active page; `-XmlModel` roots the tree at the document element and one Undo removes the drawing; and `-OrgChart` no longer resizes the active page.
- **Behavior change:** `Get-VisioPage -ID` now looks pages up by their real Visio page ID (`Page.ID`), as its documentation always said and as `Get-VisioShape -ID` does for shapes. Previously the numbers were silently treated as positions in the document, so a real ID gave the wrong page or threw (`-ID 0` threw although the first page of a new document has ID 0). **Scripts that used `-ID` as a position should switch to `-Index`**, which takes the same 1-based numbers the old behavior accepted. The `PageID` column of `Get-VisioPageCells` is now directly usable with `Get-VisioPage -ID`. Closes [#232](https://github.com/saveenr/VisioAutomation/issues/232).

### Fixed
- `New-VisioDocument -Template` now creates the new document from the template, as its documentation says. Previously the cmdlet created a blank drawing and opened the template as a separate docked stencil (an empty one in Visio 2013 and later), so the drawing was not based on the template. The template's page setup, styles and settings now apply and its stencils open and dock automatically. Passing a stencil (`.vss` or `.vssx`) to `-Template` now fails with a message that says it is a stencil and points to `-Stencil`; use `-Stencil` to open stencils. Closes [#229](https://github.com/saveenr/VisioAutomation/issues/229).
- `Format-VisioPage -Width` and `-Height` now work. Previously the cmdlet always threw a `COMException` when either was given, because the page format cells were written to the page object instead of its page sheet. (`-Orientation`, `-FitContents` and the other parameters were not affected.)
- `New-VisioHyperlink -NewWindow`, `-Default`, `-Invisible` and `-SortKey` now take effect. Previously the cmdlet accepted them and ignored them, so those hyperlink cells always stayed `FALSE` (or unset).

Both were found by the second slice of cmdlet-binding tests ([#173](https://github.com/saveenr/VisioAutomation/issues/173)).

## [4.7.3] - 2026-09-30

A patch release. There are no cmdlet changes. The module is now built and published as Release, and it bundles the updated VisioAutomation 3.1.0 library.

### Changed
- The bundled VisioAutomation library is updated to 3.1.0 (see the [NuGet changelog](../../NuGet/CHANGELOG.md)). For scripts that build models with `New-Object`: `MsaglOptions.EdgeLabelBoxSize` and `LayerSeparation` (and the matching `layerseparation`, `edgelabelboxwidth` and `edgelabelboxheight` XML render options) tighten directed-graph layouts; `OrgChartDocument.Render` now draws each root on its own page; and Box layouts with `Direction.RightToLeft` place nested containers correctly.
- Assembly metadata is SDK-generated. VisioPS keeps assembly identity 1.0.0.0, uses the module version for its file version, and includes the source commit in its informational version. Module authorship now uses `VisioAutomation contributors`; copyright notices are retained.
- Module manifest copyright text uses `SevenPens`, matching the existing LICENSE.txt notice.
- Module is now built and published as **Release** instead of Debug. The published `.zip` and PSGallery package contain optimized binaries: the JIT optimizer is enabled, where Debug builds disabled it. As with any Release build, the assemblies still carry a `DebuggableAttribute` and the `.pdb` symbol files are still included. No source-level behavior change (the C# source has no `#if DEBUG` blocks); the assemblies are slightly smaller. Closes [#177](https://github.com/saveenr/VisioAutomation/issues/177).
- Module manifest cleanup: `ModuleToProcess = 'VisioPS.dll'` switched to `RootModule = 'VisioPS.dll'` (the deprecated `ModuleToProcess` member was emitting `Publish-Module` warnings on every PSGallery upload), and `PowerShellVersion = '2.0'` bumped to `'5.1'` to match what the binary cmdlets actually require (compiled against `Microsoft.PowerShell.3.ReferenceAssemblies`, never loadable on PS &lt; 3.0; PSGallery and `Publish-VisioPSToGallery.ps1` already gate at PS 5.1). Removed the now-vestigial `CLRVersion = '4.0'` declaration; the shipping libs target .NET Framework 4.5.2 and PS 5.1 already implies CLR 4.0+. **Customer impact: zero** &mdash; aligns the manifest's declarations with what the module actually requires; no extant user becomes unable to run it. Closes [#178](https://github.com/saveenr/VisioAutomation/issues/178).

## [4.7.2] - 2026-05-06

A small patch release: a long-standing bug fix on `Set-VisioUserDefinedCell`, plus the first release published end-to-end via the new CI flow ([`release-psmodule.yml`](https://github.com/saveenr/VisioAutomation/blob/master/.github/workflows/release-psmodule.yml) + [`publish-psmodule.yml`](https://github.com/saveenr/VisioAutomation/blob/master/.github/workflows/publish-psmodule.yml)) instead of the local `Publish-VisioPSToGallery.ps1` script.

### Fixed
- **`Set-VisioUserDefinedCell`** &mdash; `-Value` and `-Prompt` parameters now actually work for plain string arguments. The cmdlet was assigning these to `.Value` and `.Prompt` as raw strings, which Visio's COM layer rejected because both cells store Visio *formulas*, not literals. The bug is long-standing (predates [4.7.0] by years; latent because anyone who hit it could work around with pre-quoted values like `-Value '"foo"'`). Pre-4.7.0 the cmdlet threw `COMException: #NAME?`; 4.7.0's detect-and-rethrow on the .NET side wrapped that as `ArgumentException` with a friendly diagnostic ("Visio rejected the formula ... use SetString ..."), but didn't actually fix the cmdlet's behavior &mdash; only made the failure more diagnosable. This fix uses the new `SetString` typed setter for `-Value` and `Core.CellValue.EncodeValue` for `-Prompt`, so a typical `Set-VisioUserDefinedCell -Name 'X' -Value 'foo'` succeeds. New regression test in `VTest.PowerShell` covers the path going forward.

## [4.7.0] - 2026-05-06

Headline change: typed setters on `CustomPropertyCells` / `UserDefinedCellCells` plus a friendly diagnostic on bad formulas, closing the long-running thread that started with [#117](https://github.com/saveenr/VisioAutomation/issues/117). Plus an audit-pass making `Get-*` cmdlets' positional bindings consistent across the module.

### Added
- **Typed setters on `CustomPropertyCells` and `UserDefinedCellCells`** for setting cell values without having to think about Visio's formula encoding. Each setter writes a correctly-encoded Visio formula and (where applicable) sets the `Type` cell to match. From PowerShell:

  ```powershell
  $cp = New-Object VisioAutomation.Shapes.CustomPropertyCells
  $cp.SetString("hello")        # Type=0 (String)
  $cp.SetNumber(42)             # Type=2 (Number)
  $cp.SetBool($true)            # Type=3 (Boolean)
  $cp.SetDate([datetime]::Now)  # Type=5 (Date)
  $cp.SetFormula("=...")        # raw escape hatch
  ```

  `UserDefinedCellCells` exposes `SetString` and `SetFormula`. The setters become the recommended replacement for raw `$cells.Formula = ...` assignment. Closes [#144](https://github.com/saveenr/VisioAutomation/issues/144).
- **`Formula` property on `CustomPropertyCells` and `UserDefinedCellCells`** as the canonical name (renamed from `Value` to surface that the cell stores a Visio formula, not a literal value).

### Deprecated
- **`CustomPropertyCells.Value` and `UserDefinedCellCells.Value`** are now `[Obsolete]` aliases for `Formula`. Existing PowerShell scripts that read or write `$cells.Value` keep working unchanged through the deprecation window. Migration: rename `$cells.Value` to `$cells.Formula`, or use the new typed setters. Part of [#144](https://github.com/saveenr/VisioAutomation/issues/144).

### Fixed
- **`Get-VisioShape`** now declares an explicit `DefaultParameterSetName = "shapebyname"`. Previously the cmdlet had three parameter sets (`active`, `shapebyname`, `shapebyid`) but no default, so a no-args `Get-VisioShape` call relied on PowerShell nondeterministically picking a set; under stricter PowerShell configurations it could throw `AmbiguousParameterSet`. The "no args returns every shape on the page" behavior is now an explicit, documented part of the cmdlet rather than an accidental fallthrough. Closes [#130](https://github.com/saveenr/VisioAutomation/issues/130).
- **`Get-VisioLockCells`** now calls `WriteObject(dic)` instead of `WriteObject(dic, true)`, matching its three sibling "Get a dictionary keyed by shape" cmdlets (`Get-VisioCustomProperty`, `Get-VisioHyperlink`, `Get-VisioUserDefinedCell`). Pure consistency fix: PowerShell special-cases `IDictionary` and doesn't enumerate it across the pipeline regardless of the flag, so observable behavior is unchanged. Closes [#129](https://github.com/saveenr/VisioAutomation/issues/129).

### Changed
- **`Set-VisioCustomProperty`** &mdash; when callers pass a manually-constructed `CustomPropertyCells` via `-Cells` whose `Formula` (formerly `Value`) field is set to a raw string instead of an encoded Visio formula, the cmdlet now surfaces an `ArgumentException` with a self-explanatory message pointing at the new typed setters (`SetString` / `SetNumber` / `SetBool` / `SetDate`) and `EncodeValues()`. Previously this path raised an opaque `COMException: #NAME?` from the underlying COM call. The default `Set-VisioCustomProperty -Value "x"` flow is unaffected (the cmdlet pre-encodes internally). Part of [#144](https://github.com/saveenr/VisioAutomation/issues/144).
- **Get-* cmdlet positional parameters &mdash; full audit pass.** Eleven `Get-*` cmdlets gain consistent positional bindings so the natural shorthand forms (`Get-VisioPage "Page-1" $doc`, `Get-VisioCustomProperty $shape`, etc.) work as users intuit. Closes [#143](https://github.com/saveenr/VisioAutomation/issues/143) (and supersedes the narrow [#142](https://github.com/saveenr/VisioAutomation/issues/142) entry below). The convention adopted is: cmdlets with both `-Name` and a single object context have `-Name` at position 0 and the object (`-Document` / `-Page`) at position 1; cmdlets with just an object context have it at position 0.
  - `Get-VisioPage`: `-Document` at position 1, `-ID` at position 0 (in its `pagebyid` set), explicit `DefaultParameterSetName = "pagebyname"` to make the no-args case deterministic (same fix shape as [#130](https://github.com/saveenr/VisioAutomation/issues/130) on `Get-VisioShape`).
  - `Get-VisioShape`: `-Name` and `-ID` at position 0 (each in its own set), `-Page` at position 1.
  - `Get-VisioDocument`: `-Name` at position 0, explicit `DefaultParameterSetName = "docbyname"`.
  - `Get-VisioCustomProperty`, `Get-VisioHyperlink`, `Get-VisioLockCells`, `Get-VisioControl`, `Get-VisioUserDefinedCell`, `Get-VisioText`, `Get-VisioShapeCells`: `-Shape` at position 0.
  - `Get-VisioPageCells`: `-Page` at position 0.
- **`Get-VisioMaster`** &mdash; `-Document` parameter is now positional at `Position = 1`, so the natural form `Get-VisioMaster "Group" $doc` works as users intuit. Previously only `-Name` had a position; an unnamed second positional argument either errored or got string-coerced into `-Name`'s array. The bind change is back-compat-safe (no idiomatic existing usage relied on the old behavior). Closes [#142](https://github.com/saveenr/VisioAutomation/issues/142).

## [4.6.1] - 2026-05-03

First release cut from the `2026_Refresh` work. Bundles the Phase 1 cleanup work and four cmdlet bug fixes.

### Fixed
- **`Lock-VisioShape` / `Unlock-VisioShape`** — the 20 lock-flag switches (`-Aspect`, `-Width`, `-Height`, `-MoveX`, `-MoveY`, `-Delete`, `-Format`, `-Rotate`, etc.) now actually bind. Previously the switches were declared without `[Parameter]` attributes, so PowerShell silently ignored them and both cmdlets were no-ops regardless of the flags passed.
- **`Export-VisioShape`** — the file-existence check was inverted. Previously, exporting to a fresh path without `-Overwrite` raised *"File already exists"*, while writing to an existing path silently overwrote regardless of `-Overwrite`. Now the cmdlet writes fresh paths normally and refuses to overwrite existing files unless `-Overwrite` is passed.
- **`New-VisioShape`** — the polyline-≥2-points and Bezier-≥4-points validations now actually throw `ArgumentOutOfRangeException`. Previously they constructed the exception object without throwing it, leaving invalid input to fail later inside Visio.

### Changed
- **Minimum .NET Framework runtime is now 4.5.2** (was 4.5). The bundled DLLs target 4.5.2; consumers running .NET Framework 4.5 or 4.5.1 will need to install 4.5.2 (universally available on supported Windows).

## Earlier versions

Versions 4.6.0 and earlier predate this changelog. See the [git history](https://github.com/saveenr/VisioAutomation/commits/master/) and [release tags](https://github.com/saveenr/VisioAutomation/releases) for details.
