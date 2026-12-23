# Changelog — VisioAutomation NuGet

All notable changes to the [`VisioAutomation2010`](https://www.nuget.org/packages/VisioAutomation2010/) NuGet package are documented here.

This package bundles `VisioAutomation.dll`, `VisioAutomation.Models.dll`, `VisioScripting.dll`, plus the supporting `Microsoft.Msagl.dll` and `GenTreeOps.dll`. For the related PowerShell module's release history see [`VisioAutomation_2010/VisioPowerShell/CHANGELOG.md`](../VisioAutomation_2010/VisioPowerShell/CHANGELOG.md).

For a per-version table of target frameworks, language levels, and Visio baselines see the [Version compatibility](https://saveenr.gitbook.io/visioautomation/reference/version-compatibility) reference page on the user-facing gitbook.

The format follows [Keep a Changelog 1.1.0](https://keepachangelog.com/en/1.1.0/) and the package follows [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

> **Contributors:** when a change affects what consumers of this NuGet package see (public API, behavior, supported runtime), add an entry under `[Unreleased]`. Pure internal/build/docs changes don't need to appear here.

## [Unreleased]

## [5.1.0] - 2026-12-22

A minor release. Data tables can size each column and row, directed graph XML can choose connector masters and set more hyperlink options, and `Client.Document.OpenOriginalDocument` opens a file itself instead of a copy. No public member is removed or renamed. One fix can change results: code that uses `TargetShapes.ResolveToSelection` now acts only on the shapes it was given, not also on shapes that were already selected.

### Added
- **`DataTableModel.ColumnWidths` and `RowHeights`** size individual columns and rows, in inches. Both are optional `double[]` properties: a column or row beyond the end of the array uses `CellWidth` or `CellHeight`, and extra entries are ignored. The default is `null`, which draws every cell at `CellWidth` by `CellHeight` as before. This restores the per-column and per-row sizing that left the public API with `DrawDataTable` in 5.0.0. ([#223](https://github.com/saveenr/VisioAutomation/issues/223))
- **`DirectedGraphDocument.Styling`, and directed graph XML `connectormaster` and `connectorstencil` on `<documentoptions>`.** A document can now carry its own `DirectedGraphStyling` (the connector master and stencil for its edges). When set it is used instead of the styling passed to `DrawDirectedGraphDocument`, so a document is drawn the same way however it is drawn; an edge's own `MasterName` and `StencilName` still win over both. In XML, set both attributes or neither; setting only one raises `ArgumentException`. Default is `null`, which keeps today's behavior. Related to [#236](https://github.com/saveenr/VisioAutomation/issues/236), [#301](https://github.com/saveenr/VisioAutomation/issues/301).
- **Directed graph XML: per-edge `master` and `stencil`.** A `<connector>` accepts optional `master` and `stencil` attributes that choose the connector master for that edge instead of the page-wide `Dynamic connector` from `connec_u.vss`. Set both or neither; setting only one raises `ArgumentException` naming the connector. They apply to dynamic connectors (`usedynamicconnectors="true"`); with `false` the edges are drawn from the routing geometry instead and the attributes have no effect. Related to [#236](https://github.com/saveenr/VisioAutomation/issues/236), [#299](https://github.com/saveenr/VisioAutomation/issues/299).
- **Directed graph XML: more `<hyperlink>` attributes.** A `<hyperlink>` accepts optional `extrainfo`, `frame`, `sortkey`, `newwindow`, `default` and `invisible` attributes. The three switches must be `true` or `false`; anything else raises `ArgumentException` naming the attribute. Related to [#236](https://github.com/saveenr/VisioAutomation/issues/236), [#303](https://github.com/saveenr/VisioAutomation/issues/303).
- **`Client.Document.OpenOriginalDocument(string filename)`** opens the file itself, so saving the document changes the file. `OpenDocument` still opens an unsaved copy. ([#317](https://github.com/saveenr/VisioAutomation/issues/317))

### Fixed
- **`Client.Model` draw methods now check their arguments.** A null model, a `DataTableModel` without a `DataTable` or an `XmlModel` without an `XmlDocument` raises `ArgumentNullException` (it used to fail with `NullReferenceException`). A `DirectedGraphDocument` that contains a null layout raises `ArgumentException` before a document is created, so no stray document is left open. A cell size that is not greater than zero raises `ArgumentOutOfRangeException` naming the property. ([#223](https://github.com/saveenr/VisioAutomation/issues/223))
- `DrawGridIntoPage`, `DrawDataTableModelIntoPage` and `DrawXmlModelIntoPage` now write verbose messages, like the org chart and directed graph draw methods. ([#223](https://github.com/saveenr/VisioAutomation/issues/223))
- **`Dom.Hyperlink` `SortKey`, `NewWindow`, `Default` and `Invisible` were ignored when a model was drawn.** The renderer had those four assignments commented out, so setting them on a `Dom.Hyperlink` (and on a `DirectedGraph` node's `Hyperlinks`) had no effect. They are now written to the hyperlink's ShapeSheet cells. [#303](https://github.com/saveenr/VisioAutomation/issues/303).
- **`Client.Page.DuplicatePage` and `DuplicatePageToDocument` now work when the source page is not in the active document, or (for `DuplicatePageToDocument`) is not the active page.** They used to throw and leave an extra page behind. `DuplicatePageToDocument` keeps the active document and page as they were; `DuplicatePage` still makes the new page active. ([#316](https://github.com/saveenr/VisioAutomation/issues/316))
- **`Client` methods that need a Visio application now throw `ArgumentException` ("No Visio Application available") when none is attached.** They used to fail with `NullReferenceException`, because the check never ran. `Client.Document.HasActiveDocument` returns `false` in that case. ([#318](https://github.com/saveenr/VisioAutomation/issues/318))
- **`TargetShapes.ResolveToSelection` now selects only the given shapes.** It used to add them to the current selection, so the operation that followed also acted on shapes that were already selected. ([#314](https://github.com/saveenr/VisioAutomation/issues/314))

## [5.0.0] - 2026-11-20

A major release. Four public types and members that nothing in the library or the PowerShell module used are removed: the Box layout, the form page model, `Client.Developer` and the public `Client.Model.DrawDataTable`. The `Client.Model` draw methods are renamed so each name says where the output goes; the old names still work and are marked `[Obsolete]`. A directed graph layout's page border now takes effect when you draw a document. Code that does not use the removed members needs no changes.

### Added
- `MsaglOptions.IsPageBorderWidthSet` reports whether `PageBorderWidth` has been assigned on that instance.
- **Directed graph XML: a page can set its own margin.** The `<renderoptions>` element of a `<page>` accepts optional `borderwidth` and `borderheight` attributes, in inches, like the ones on `<documentoptions>`. A page that sets either one uses its own margin instead of the document's; a side it leaves out follows the document's border size. Pages that set neither are unchanged. This is how XML and `Out-VisioApplication` users reach the per-page margin.

### Changed
- **Behavior change: a directed graph layout's `LayoutOptions.PageBorderWidth` now applies when you draw with `Client.Model.DrawDirectedGraphDocument`.** A layout that sets it gets that margin on its page. A layout that does not set it uses the document's `BorderSize` (1.0 by default, or the `borderwidth` and `borderheight` attributes of an XML document), exactly as before, so existing documents come out the same. Before, the document's `BorderSize` silently overrode `PageBorderWidth` on this path, so setting it had no effect. Setting it to 0.5, the value an unset layout reads as, now counts as set and also takes effect, and a document with several layouts can use a different margin on each page. Drawing with `MsaglRenderer` directly is unchanged. Related to [#223](https://github.com/saveenr/VisioAutomation/issues/223).

### Deprecated
- **`Client.Model` draw methods are renamed so the name says where the output goes.** `DrawGrid` is now `DrawGridIntoPage`, `DrawDataTableModel` is now `DrawDataTableModelIntoPage`, `DrawXmlModel` is now `DrawXmlModelIntoPage`, and `DrawOrgChart` is now `DrawOrgChartDocument`, which also drops the `TargetPage` parameter and uses the application attached to the client, like `DrawDirectedGraphDocument` (the chart is drawn into a new document, and the page you passed was only used to find the application). The old names still work and forward to the new ones (the old `DrawOrgChart` ignores its `TargetPage`), but are marked `[Obsolete]` and will be removed in a later release. The Undo entries for the grid, data table and XML model draws carry the new names. `Out-VisioApplication` is unchanged. Related to [#223](https://github.com/saveenr/VisioAutomation/issues/223).

### Removed
- **Breaking: the Box layout is removed.** `BoxLayout`, `Container`, `Box`, `Node`, `Direction`, `AlignmentHorizontal` and `AlignmentVertical` (namespace `VisioAutomation.Models.Layouts.Box`) are gone from `VisioAutomation.Models`. They computed positioned rectangles for nested containers but drew nothing, and no `client.Model` method, cmdlet or DOM renderer used them, so a caller had to draw the rectangles themselves. There is no replacement; the Tree, Grid, Container and directed graph layouts remain. Closes [#218](https://github.com/saveenr/VisioAutomation/issues/218).
- **Breaking: `Client.Model.DrawDataTable` is no longer public.** It drew a data table onto a page from raw pieces (a `DataTable`, widths, heights and cell spacing) and returned the shapes. Its only caller in the library, and the only path from PowerShell, was `DrawDataTableModel`, so it is now internal and renamed; use `DrawDataTableModel`, which takes a `DataTableModel`. **There is no public way left to size individual columns or rows**: `DataTableModel` has one `CellWidth` and one `CellHeight`, and no public method returns the drawn shapes. Separately, the Undo entry for a data table is now named `DrawDataTableModel` (it was `DrawDataTable`). Related to [#223](https://github.com/saveenr/VisioAutomation/issues/223).
- **Breaking: `Client.Developer` and `DeveloperCommands` are removed.** The group drew diagrams and documents of the library's own API and of the Visio interop enums. Removed members: `DrawScriptingDocumentation`, `DrawInteropEnumDocumentation`, `DrawNamespaces` (both overloads), `DrawNamespacesAndClasses` (both overloads), `GetInteropEnums`, `GetInteropEnum`, `GetEnum` and `GetTypes`. The public model types `VisioScripting.Models.EnumType` and `EnumValue`, which only this group used, are removed with it. `Client` now has 24 command groups. There is no replacement; no PowerShell cmdlet used the group, so the PowerShell module is unaffected.
- **Breaking: the form page model is removed.** `FormDocument`, `FormPage`, `TextBlock`, `InteractiveRenderer` and `PageMargin` (namespace `VisioAutomation.Models.Documents.Forms`) are gone from `VisioAutomation.Models`. They generated printable, document-style pages and had no entry point other than building the objects by hand; the only callers were two `client.Developer` methods, which are removed (see the entry above), and one sample, which is removed with them. There is no direct replacement; if you built pages with these types, draw the shapes with the declarative DOM (`VisioAutomation.Models.Dom`) or the core library instead. Closes [#220](https://github.com/saveenr/VisioAutomation/issues/220).

## [4.0.0] - 2026-11-01

A major release with one change: the minimum .NET Framework runtime rises from 4.5.2 to 4.7.2. There are no removed or renamed public members, so code that already runs on 4.7.2 or later needs no changes.

### Changed
- **Breaking: the minimum .NET Framework runtime is now 4.7.2** (was 4.5.2). `VisioAutomation.dll`, `VisioAutomation.Models.dll` and `VisioScripting.dll` now target `net472`, and the package's `lib` folder and dependency group are `net472`. Consumers on .NET Framework 4.5.2 through 4.7.1 must move to 4.7.2 or stay on 3.2.0. 4.7.2 is built in to Windows 10 1809 / Windows Server 2019 and later; the Windows 10 LTSB 2016 constraint that held this back ended on 2026-10-13. Closes [#174](https://github.com/saveenr/VisioAutomation/issues/174).

## [3.2.0] - 2026-10-01

A minor release. It exposes more of the directed graph model through the XML format and fixes ten bugs in `VisioScripting` and `VisioAutomation.Models`. Two behaviors change: `Client.Document.NewDocumentFromTemplate` now creates the drawing from the template (it used to create a blank drawing and open the template as a separate stencil), and `Client.Model.DrawOrgChart` no longer resizes the page you pass it. The other fixes make documented behavior work. There are no removed or renamed public members.

### Added
- More of the directed graph model can now be set from the directed graph XML format. Every addition is optional, so existing XML loads as before. Part of [#225](https://github.com/saveenr/VisioAutomation/issues/225):
  - `<documentoptions template="..." borderwidth="..." borderheight="..." />` as a child of `<directedgraph>` sets `DirectedGraphDocument.Template` and `BorderSize`. If only one border attribute is given, the other keeps its default.
  - On `<shape>`: `width` and `height` (both or neither) set the node `Size`; `<hyperlink name address subaddress description />` children add hyperlinks (the `url` attribute's link stays first); a `<cells><cell name="..." value="..." /></cells>` child sets any cell of `VisioAutomation.Models.Dom.ShapeCells` by property name (for example `FillForeground`, `LineColor`, `CharSize`); and `<customprop>` takes optional `type` (`string`, `number`, `boolean` or `date`), `label`, `prompt` and `format` attributes.
  - On `<connector>`: a per-edge `connectortype` that overrides the page setting, a `<cells>` child (explicit cells win over the `color`, `weight` and arrow defaults), and `<customprop>` children.

### Fixed
- `Client.Document.NewDocumentFromTemplate` now creates the drawing from the template (Visio's `AddEx` with no flags): the drawing gets the template's page setup, styles and settings, and the stencils in the template's workspace are opened and docked. Previously it created a blank drawing and opened the template as a separate docked stencil (an empty one in Visio 2013 and later), so the drawing was not based on the template. This is what `New-VisioDocument -Template` and a directed graph document's `Template` (the XML `<documentoptions template="..." />`) use. A null, empty or whitespace template still gives a blank drawing; a template file that does not exist throws without leaving a stray blank drawing; and passing a stencil (`.vss` or `.vssx`) now throws an `ArgumentException` that says so, before anything is created (it used to fail with an opaque COM error after leaving a blank drawing open). Closes [#229](https://github.com/saveenr/VisioAutomation/issues/229).
- `Client.Page.SetFormatCells` now writes the page format cells to the page sheet. Previously it committed them to the `Page` object, which always threw a `COMException`, so `Format-VisioPage -Width` / `-Height` could not work. Found by the cmdlet-binding tests ([#173](https://github.com/saveenr/VisioAutomation/issues/173)).
- `HyperlinkHelper.Add` (and so `Client.Hyperlink.AddHyperlink`) now applies the `NewWindow`, `Default`, `Invisible` and `SortKey` cells of the `HyperlinkCells` it is given. Previously it ignored them, so the cells always stayed `FALSE` (or unset).
- `Client.Model.DrawOrgChart`, and so `Out-VisioApplication -OrgChart`, no longer resizes the page passed as its `TargetPage`. The chart is drawn in a new document, and each of its pages is already sized by the render, but the call also resized the caller's own page to fit its contents, which shrank that page for no reason. The `TargetPage` now only supplies the application. Closes [#219](https://github.com/saveenr/VisioAutomation/issues/219).
- Custom properties set on a directed graph connector (`Edge.CustomProperties`) are now applied to the drawn connector, for both dynamic and Bezier connectors. Previously the renderer ignored them.
- `Client.Model.DrawDirectedGraphDocument` now honors its `DirectedGraphStyling` parameter. Previously the argument was accepted and ignored, so every page was drawn with the default styling (the `Dynamic Connector` master from `connec_u.vss`). A null styling still means the default. Closes [#197](https://github.com/saveenr/VisioAutomation/issues/197).
- `Client.Model.DrawXmlModel` is now wrapped in an undo scope, like `DrawGrid` and `DrawDataTable`, so a single Undo removes the whole drawing. Previously Undo did not remove it. Closes [#222](https://github.com/saveenr/VisioAutomation/issues/222).
- `Client.Model.DrawDataTable` now honors its `widths` and `heights` arguments, and `DataTableModel.CellWidth` / `CellHeight` now take effect. Previously every cell was drawn 1 x 1 inch and only the spacing was used. **Behavior change:** a caller that passed sizes other than 1 inch will now get a resized table. A column or row beyond the end of its list keeps the 1 inch default, a zero or negative size throws `ArgumentOutOfRangeException`, and `DataTableModel` now defaults `CellWidth` and `CellHeight` to 1.0 so a model that does not set them draws exactly as before. Closes [#206](https://github.com/saveenr/VisioAutomation/issues/206).
- `Client.Model.DrawDataTableModel` now draws on the `TargetPage` it is given. Previously it resolved the argument and then always drew on the active page. Closes [#207](https://github.com/saveenr/VisioAutomation/issues/207).
- `Client.Model.DrawXmlModel` now draws the document element as the root of the tree, labelled with its name. Previously the top node was labelled `#document` and the document element's own name was never drawn. **Behavior change:** the top label of every XML tree changes from `#document` to the document element's name. An `XmlDocument` with no document element now throws `ArgumentException` instead of `NullReferenceException`. Closes [#208](https://github.com/saveenr/VisioAutomation/issues/208).

## [3.1.0] - 2026-09-30

A minor release. It adds directed-graph spacing options (also available as XML `<renderoptions>` attributes) and four `VisioScripting.Client` facade methods, fixes two `VisioAutomation.Models` bugs (org chart multiple roots and Box right-to-left placement), and ships Release builds. Several `VisioScripting` plumbing types that were public are now `internal` (see Removed); the usage audit in [#156](https://github.com/saveenr/VisioAutomation/issues/156) found no external consumers.

### Added
- `MsaglOptions.EdgeLabelBoxSize` and `MsaglOptions.LayerSeparation` for tuning directed-graph layout spacing. `EdgeLabelBoxSize` (default 1.0 x 0.5 inches, the previous hardcoded value) is the space reserved for every edge's label, even unlabeled edges; smaller values give tighter layers. `LayerSeparation` (default null = MSAGL's own default) sets the minimum distance between layers in inches. Defaults preserve existing layouts. The directed graph XML `<renderoptions>` element accepts matching optional attributes: `layerseparation`, `edgelabelboxwidth` and `edgelabelboxheight` (inches).
- New facade methods on `VisioScripting.Client` for operations that previously required reaching past the facade. These are the canonical entry points going forward and align with the hybrid public-API contract decided in [#156](https://github.com/saveenr/VisioAutomation/issues/156). Part of [#182](https://github.com/saveenr/VisioAutomation/issues/182).
  - `Client.Model.LoadDirectedGraphFromXml(XDocument)` returns a `DirectedGraphDocument` (replaces `DirectedGraphDocumentLoader.LoadFromXml`).
  - `Client.Model.LoadOrgChartFromXml(XDocument)` returns an `OrgChartDocument` (replaces `OrgChartDocumentLoader.LoadFromXml`).
  - `Client.Page.GetPageDimensions(TargetPages)` returns `List<PageDimensions>` (replaces the static `PageDimensions.Get_PageDimensions`).
  - `Client.Selection.GetShapeDimensions(TargetShapes)` returns `List<ShapeDimensions>` (replaces the static `ShapeDimensions.Get_ShapeDimensions`).

### Changed
- Assembly metadata is SDK-generated. Assembly identity remains 1.0.0.0; file versions track the package version and informational versions include the source commit. Package authorship now uses `VisioAutomation contributors`; copyright notices are retained and obsolete `owners` metadata is removed.
- NuGet packages and raw-DLL release archives now contain Release builds instead of Debug builds. Local packaging requires building the Release configuration first.
- Package copyright text uses `Copyright SevenPens`, matching the existing LICENSE.txt notice.

### Removed
- `VisioScripting.Loaders.DirectedGraphDocumentLoader` and `VisioScripting.Loaders.OrgChartDocumentLoader` are now `internal`. Direct consumers should switch to `Client.Model.LoadDirectedGraphFromXml` / `Client.Model.LoadOrgChartFromXml`. Part of [#182](https://github.com/saveenr/VisioAutomation/issues/182) (Phase B).
- Static `Get_PageDimensions` / `Get_ShapeDimensions` factory methods on `VisioScripting.Models.PageDimensions` / `Models.ShapeDimensions` are now `internal`. Use `Client.Page.GetPageDimensions` / `Client.Selection.GetShapeDimensions` instead. The data-carrier types themselves remain `public` (they are return values). Part of [#182](https://github.com/saveenr/VisioAutomation/issues/182) (Phase B).
- Unused `LoadFromXml(Client, string filename)` overloads on both `DirectedGraphDocumentLoader` and `OrgChartDocumentLoader`. Each was an internal convenience that loaded the XML file and deferred to the `XDocument` overload; no external caller ever invoked them. Part of [#182](https://github.com/saveenr/VisioAutomation/issues/182) (Phase B).
- The plumbing types `VisioScripting.CommandTarget`, `VisioScripting.CommandTargetFlags`, and `Client.GetCommandTarget(CommandTargetFlags)` are now `internal`. The remaining `public` helpers in `VisioScripting.Helpers` (`WildcardHelper`, `InteropHelper`, `SelectionHelper`) are also now `internal`. None of these appear in any documented `*Commands` method signature; they are implementation detail of the `Client` facade. The new public-API contract is captured in [`docs/decisions/visioscripting-public-api.md`](https://github.com/saveenr/VisioAutomation/blob/master/docs/decisions/visioscripting-public-api.md). Part of [#182](https://github.com/saveenr/VisioAutomation/issues/182) (Phase C).
- Vestigial `<frameworkAssembly>` reference to `Microsoft.Office.Interop.Visio` in `VisioAutomation2010.nuspec`. The PIA is already bundled directly through the package's `<files>` section, so the additional declaration was redundant and was technically misleading (a `<frameworkAssembly>` reference implies the assembly ships with the .NET Framework itself, which the Visio PIA does not). No consumer behavior change. Closes [#176](https://github.com/saveenr/VisioAutomation/issues/176).

### Fixed
- `OrgChartDocument.Render` now renders each root on its own page. Previously every page was built from the first root (`OrgCharts[0]`), so a document with several roots showed the first chart on every page. Closes [#201](https://github.com/saveenr/VisioAutomation/issues/201).
- `VisioAutomation.Models.Layouts.Box` containers laid out with `Direction.RightToLeft` now place their children relative to the container's X origin. Previously the starting x was computed from the Y origin, so children landed in the wrong place whenever the container's origin Y differed from its X (for example a right-to-left container nested in a vertical one). Closes [#202](https://github.com/saveenr/VisioAutomation/issues/202).
- XML error-log parsing now accepts Visio's space-padded single-digit dates (for example, `Mon May  4`) instead of failing when older sessions occur in a log.
- `MsaglRenderer` now honors `Node.Size` when `Node.Cells` is also set on a directed-graph node. Previously the `Cells` assignment overwrote the entire `shape_node.Cells` object, silently dropping the `XFormWidth` / `XFormHeight` populated from `Size`, so the rendered shape came out at the master's default size instead of the requested `Size`. Now the user's `Cells` is merged onto the existing cells via `ApplyFormulasTo`, which preserves Size-derived width/height. Closes [#82](https://github.com/saveenr/VisioAutomation/issues/82).

  Precedence is now field-by-field rather than all-or-nothing. Only the styling-only row's behavior changes; all other scenarios are unaffected:

  | Scenario | Pre-fix | Post-fix |
  |---|---|---|
  | Only `Size` set | `Size` | `Size` |
  | Only `Cells.XFormWidth/Height` set | `Cells` | `Cells` |
  | Both `Size` AND `Cells.XFormWidth/Height` set | `Cells` | `Cells` |
  | `Size` set + `Cells` styling-only (no width/height) | **Master default** (bug) | **`Size`** (fix) |
  | Neither set | Master default | Master default |

## [3.0.0] - 2026-05-07

Major version bump. Several behavior changes that affect callers:

- The exception type thrown by `CustomPropertyHelper.Set` and `UserDefinedCellHelper.Set` for malformed values changes from `COMException` to `ArgumentException` (with the original `COMException` preserved as `InnerException`).
- `Client.Model.DrawDirectedGraphDocument` now respects each layout's `UseDynamicConnectors` setting from XML, instead of hardcoding it to `false`.
- `DirectedGraphDocumentLoader.LoadFromXml` now rejects non-`<directedgraph>` root elements that previously parsed silently.
- Minimum supported .NET Framework rises from 4.0 to 4.5.2 (binary-breaking for consumers still on net40).

Source compatibility for property accesses is preserved: the new `Formula` property on `CustomPropertyCells` and `UserDefinedCellCells` is paired with an `[Obsolete]` `Value` alias scheduled for removal in a later release.

### Changed
- Minimum required .NET Framework raised from 4.0 to **4.5.2**. .NET Framework 4.5.2 was released in 2014 and has shipped via Windows Update for years, so consumers on a current Windows machine are essentially unaffected. The package's `lib\` folder also moves from `lib\net40` to `lib\net452`, correctly reflecting the binaries' actual target framework — the previous `lib\net40` claim would silently install the assemblies into a `net40` project where they would fail to load.
- Replaced the deprecated `<licenseUrl>` nuspec element with the modern SPDX `<license type="expression">MIT</license>` form. The license itself is unchanged (still MIT) — only the metadata representation differs, which is what nuget.org's package page now expects.
- The package now includes a `README.md` at its root (sourced from the repo's [`readme.md`](https://github.com/saveenr/VisioAutomation/blob/master/readme.md)) so the package page on nuget.org renders project content directly instead of just metadata.

### Added
- `DirectedGraphDocumentLoader.LoadFromXml` now honors a `connectortype` attribute on `<renderoptions>`, accepting `Curved` (default), `Straight`, or `RightAngle`. Previously the connector type was hardcoded to `Curved` regardless of XML, so every directedgraph rendered from XML had curved connectors. Closes [#140](https://github.com/saveenr/VisioAutomation/issues/140) (sub-issue of [#105](https://github.com/saveenr/VisioAutomation/issues/105)).
- `DirectedGraphDocumentLoader.LoadFromXml` now honors a `direction` attribute on `<renderoptions>`, accepting `TopToBottom` (default), `BottomToTop`, `LeftToRight`, or `RightToLeft`. Also accepts a `layout` attribute, currently `Sugiyama`-only (any other value raises `ArgumentException` with a descriptive message). Closes [#141](https://github.com/saveenr/VisioAutomation/issues/141) (sub-issue of [#105](https://github.com/saveenr/VisioAutomation/issues/105)).
- `DirectedGraphLayout.LayoutOptions` (new public `MsaglOptions` property) carries per-page layout settings parsed from `<renderoptions>`. Defaults to a fresh `MsaglOptions()` for programmatically constructed layouts.
- Typed setters on `CustomPropertyCells`: `SetString(string)`, `SetNumber(int)`, `SetNumber(double)`, `SetBool(bool)`, `SetDate(DateTime)`, `SetFormula(string)`. Each emits a correctly-encoded Visio formula and sets `Type` to match. New canonical replacement for raw `Formula = ...` assignment, which is a foot-gun for string values (a bare identifier like `"testVal"` is parsed as a name reference, not a literal). Closes [#144](https://github.com/saveenr/VisioAutomation/issues/144).
- Typed setters on `UserDefinedCellCells`: `SetString(string)`, `SetFormula(string)`. Same idea, simpler surface (no `Type` field). Closes [#144](https://github.com/saveenr/VisioAutomation/issues/144).
- `Formula` property on `CustomPropertyCells` and `UserDefinedCellCells` (renamed from `Value` to surface that the cell stores a Visio formula, not a literal value).

### Changed
- `CustomPropertyHelper.Set` and `UserDefinedCellHelper.Set` now wrap Visio's formula-error `COMException` (`#NAME?`, `#VALUE!`, etc.) in an `ArgumentException` with a self-explanatory message pointing at `SetString` / `EncodeValues`. **Behavior change:** callers that catch `COMException` from these methods will need to catch `ArgumentException` instead (or both). The original `COMException` is preserved as `InnerException`. Part of [#144](https://github.com/saveenr/VisioAutomation/issues/144).

### Deprecated
- `CustomPropertyCells.Value` and `UserDefinedCellCells.Value` are now `[Obsolete]` aliases for `Formula`. Source compatibility preserved through the deprecation window; the alias is scheduled for removal as part of the Phase 3 modernization work. Migration: rename `cells.Value` to `cells.Formula`, or use the new typed setters (`SetString`, etc.). Part of [#144](https://github.com/saveenr/VisioAutomation/issues/144).

### Changed
- `Client.Model.DrawDirectedGraphDocument` now respects each layout's `LayoutOptions` (the per-page `MsaglOptions`) when rendering, instead of always overriding `UseDynamicConnectors` to `false` and ignoring the parsed `usedynamicconnectors` / `scalingfactor` from XML. **Behavior change:** XML `<renderoptions>` attributes that were previously parsed but silently dropped now actually take effect; programmatic callers who relied on the hardcoded `UseDynamicConnectors=false` should set it explicitly on `dg_layout.LayoutOptions` before calling.
- `DirectedGraphDocumentLoader.LoadFromXml` now validates that the root XML element is `<directedgraph>` and throws `ArgumentException` otherwise. This is the same root name the `Import-VisioModel` cmdlet has always required; the bare loader API previously accepted any root and silently parsed only its `<page>` children, which let typos like `<autolayoutdrawing>` succeed without warning. Surfaces the schema mismatch that bit the [#105](https://github.com/saveenr/VisioAutomation/issues/105) reporter. The four in-repo test fixtures (`VTest/datafiles/directed_graph_*.xml`) have been re-rooted from `<autolayoutdrawing>` to `<directedgraph>` to match.

### Fixed
- `OrgChartDocument.Render` no longer fails with `COMException: File not found` on Visio 2013+. The default `OrgChartStyling.Visio2013Template` was hardcoded to `orgch_u.vst`, but Visio 2013 replaced binary `.vst` templates with XML-based `.vstx` and modern Visio installs only ship `orgch_u.vstx`. Updated to `orgch_u.vstx`. Visio 2010 (`Visio2010Template = "orgch_u.vst"`) is unchanged.
- `GeometrySection.Render` now returns the section index Visio assigned to the newly-added geometry section, instead of always returning the literal `0`. This matches the API's stated intent (and the [Geometry](https://saveenr.gitbook.io/visioautomation/geometry) gitbook page's claim) so that callers adding multiple geometry sections can target a specific one by index. Closes [#128](https://github.com/saveenr/VisioAutomation/issues/128).

## Earlier versions

Versions 2.6.0 and earlier predate this changelog. See the [git history](https://github.com/saveenr/VisioAutomation/commits/master/) and [release tags](https://github.com/saveenr/VisioAutomation/releases) for details.
