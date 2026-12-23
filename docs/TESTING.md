# Testing

Design and conventions of the test suite. For *running* tests (commands, prerequisites, IDE flow) see [BUILDING.md](BUILDING.md). For per-project breakdowns see each project's own README.

## The four test projects

All under `VisioAutomation_2010/`:

| Project | Tests | Library under test | README |
|---|---:|---|---|
| `VTest` | 108 | `VisioAutomation` (core) | [VTest/README.md](../VisioAutomation_2010/VTest/README.md) |
| `VTest.Models` | 104 | `VisioAutomation.Models` (DOM, layouts) | [VTest.Models/README.md](../VisioAutomation_2010/VTest.Models/README.md) |
| `VTest.Scripting` | 48 | `VisioScripting` (high-level facade) | [VTest.Scripting/README.md](../VisioAutomation_2010/VTest.Scripting/README.md) |
| `VTest.PowerShell` | 84 | `VisioPowerShell` (cmdlets) | [VTest.PowerShell/README.md](../VisioAutomation_2010/VTest.PowerShell/README.md) |

256 tests passed with no skips on 2026-09-30 (Release build of `master` at `581ad539`). Three regression tests (`DrawXmlModel_IsUndoneByASingleUndo`, `DrawDirectedGraphDocument_UsesTheEdgeMasterFromTheStylingParameter` and `DrawOrgChart_DrawsInANewDocumentAndLeavesTheTargetPageAlone`) and the 23 tests in `DirectedGraphXmlOptionsTests` have since been added to `VTest.Models`; Debug runs of `VTest.Models`, `VTest.Scripting` and `VTest.PowerShell` on 2026-10-01 passed 104, 43 and 27 tests; the PowerShell project has since grown to 84 tests (second slice of cmdlet-binding tests, the `Get-VisioPage -ID` / `-Index` tests, [#232](https://github.com/saveenr/VisioAutomation/issues/232), and the `New-VisioDocument -Template` tests, [#229](https://github.com/saveenr/VisioAutomation/issues/229)) and `VTest.Scripting` to 48 (the `NewDocumentFromTemplate` tests). Counts come from the Release TRX. [HANDOVER.md](HANDOVER.md) records the environment and the original evidence, taken at 237 tests on 2026-09-29.

## Framework: MSTest 4.x

Tests use **MSTest 4.x** (`MSTest.TestAdapter` + `MSTest.TestFramework` 4.2.2). The MSTest 4.x upgrade landed in Phase 1 of the 2026 refresh; the suite was previously on the MSTest beta. See [futures/tests.md](futures/tests.md#evaluate-modern-testing-stack-options) → *Evaluate modern testing-stack options* for the survey of alternatives (Verify, Shouldly, FsCheck, xUnit) considered and what we picked / deferred / rejected.

`MSTest.Analyzers` 4.2.2 is wired into all four test projects. Severity defaults are kept for most rules; **MSTEST0030 is promoted to `error`** in [`VisioAutomation_2010/.editorconfig`](../VisioAutomation_2010/.editorconfig). See *Quality gates* below.

## Design constraints

These three are load-bearing — every other choice in the test infrastructure follows from them.

### 1. Tests run against a real Visio install

There is no mock or fake Visio. Tests instantiate `Microsoft.Office.Interop.Visio.Application`, manipulate real shapes, and verify behavior by reading back actual ShapeSheet values.

**Full decision record:** [`decisions/tests-need-visio.md`](decisions/tests-need-visio.md) explains why mocks cannot replace Visio integration tests. CI runs only `ManifestTests` and `SessionTests`, which need no Visio; the full suite runs locally. Some additional pure-data tests also need no Visio, but they are not part of the CI filter.

### 2. Tests run sequentially, not in parallel

MSTest's parallel execution is not enabled. Visio doesn't tolerate concurrent COM clients well, and the bottleneck for this suite is Visio's cold-start time, not test-runner overhead.

### 3. One Visio process per test host (singleton)

Each test project shares a single `Visio.Application` instance across all its tests via `VTest.Framework.VTestAppRef`. Tests obtain it through `this.GetVisioApplication()` (inherited from `Framework.VTest`) or via `GetScriptingClient()`. Reusing the instance avoids paying Visio's cold-start cost per test.

## Shared infrastructure

Three of the four test projects (`VTest`, `VTest.Models`, `VTest.Scripting`) inherit from a common base class and share lifecycle infrastructure. `VTest.PowerShell` is the exception — it tests through a PowerShell runspace and has its own pattern.

### `Framework.VTest` base class

Lives in `VTest/Framework/VTest.cs`. Marked `[TestClass]` itself but contains no test methods. Provides:

- `GetVisioApplication()` — returns the per-testhost singleton.
- `GetNewPage()` / `GetNewPage(string suffix)` / `GetNewPage(Size)` — creates a fresh page; uses the calling method name as the page name (via `StackFrame`).
- `GetNewDoc()` — creates a new document and tags it with the calling method's name.
- `GetScriptingClient()` — returns a `VisioScripting.Client` wrapping the singleton.
- `GetSize(IVisio.Shape)` / `SetPageSize(...)` / `GetPageSize(...)` — geometry helpers.
- `get_datafile_content(name)` — loads test data files from the build output directory.

### `Framework.VTestAppRef` singleton

`VTest/Framework/VTestAppRef.cs`. Per-testhost field of type `IVisio.Application`. `GetVisioApplication()` lazily creates the instance, recreates it on `COMException` (i.e., if Visio was closed externally between tests). `QuitVisioApplication()` closes all open documents and quits Visio — called from each project's `[AssemblyCleanup]`.

### `[AssemblyCleanup]` orphan-prevention

`VTest`, `VTest.Models`, and `VTest.Scripting` each carry an `AssemblyHooks.cs` with `[AssemblyCleanup]` calling `VTestAppRef.QuitVisioApplication()`. **Don't try to share this via the base class**: `[AssemblyCleanup]` is per-assembly and not inherited. `VTest.PowerShell` instead closes its cmdlet-owned application during class cleanup and disposes its runspace.

### Data files

Test fixtures (`VTest/datafiles/*`) are tagged `<Content Include="..." CopyToOutputDirectory="Always" />` in the csproj. They get copied alongside the test DLL automatically.

**Don't add `[DeploymentItem]` attributes.** Phase 1 commit `5cbf11cd` removed them — they were redundant given the `CopyToOutputDirectory` flag, and their only effect was triggering VS Test Explorer's deployment-mode behavior, which in turn dropped runtime dependencies on the floor.

### `VTest.PowerShell`: cmdlet-binding tests via `InvokeScript` / `InvokeScriptStrict`

`VTest.PowerShell` doesn't share the `Framework.VTest` base class; it tests cmdlets via a real PowerShell runspace hosted by [`VisioPSSession`](../VisioAutomation_2010/VTest.PowerShell/VisioPSSession.cs). Two paths are available:

The harness registers the exact test-build assembly before opening the runspace and uses `PSThreadOptions.UseCurrentThread`. This keeps direct helpers and script execution on the same thread when sharing Visio COM objects. `SessionTests` verifies that cmdlets are available with module autoloading disabled and come from the expected assembly. The export tests cover shared-object selection and file overwrite behavior.

- **`Cmd_*` helpers** (e.g. `Cmd_New_VisioDocument`) — instantiate a cmdlet object in C# and call `cmd.Invoke()` directly. Bypasses PowerShell's parameter binder. Convenient for setup, but **wrong for tests of binding behavior**.
- **`InvokeScript<T>` / `InvokeScriptStrict<T>`** — execute a PowerShell script through the runspace, exercising the real binder. Required for any test of positional binding, switch parameters, parameter sets, or pipeline binding.

#### When to use which `InvokeScript` variant

`InvokeScriptStrict<T>` is `InvokeScript<T>` with `$ErrorActionPreference = 'Stop'` prepended. **Use it for every test that expects a cmdlet to throw**, and for any test that wants a non-fatal record a cmdlet writes to the error stream (`WriteError`) to fail the test instead of being silently dropped. The script-driven helpers below use it for that reason.

Plain `InvokeScript<T>` is for scripts that are expected to succeed. A cmdlet failure inside it does not reach a `try`/`catch` in the test: it lands on the error stream and `Invoke` returns normally. Cmdlets report validation failures with `ThrowTerminatingError` (through `VisioCmdlet.ThrowError`, [#191](https://github.com/saveenr/VisioAutomation/issues/191)), but that is still only a statement-terminating error when it runs inside a script.

**Beware the shared runspace.** `$ErrorActionPreference = 'Stop'` set by `InvokeScriptStrict` persists in the session after the call returns. A plain `InvokeScript<T>` throw test therefore passes whenever an earlier test happened to use `InvokeScriptStrict`, and fails when it runs alone or first. `ExportVisioShape_TargetExists_NoOverwrite_Throws` and the two `NewVisioShape_*_Throws` tests hid exactly this ([#190](https://github.com/saveenr/VisioAutomation/issues/190)). When you add a throw test, run it by itself as well as with its class.

With `InvokeScriptStrict<T>` the exception reaches the test's `try`/`catch`. The original exception is `InnerException`, and `ex.ErrorRecord.FullyQualifiedErrorId` starts with the cmdlet's stable error ID (for example `VisioAutomation.NewVisioShape.PolylineNeeds2Points,`; PowerShell appends the cmdlet type name).

#### Script-driven tests: `RunInNewDocument` and `ExpectFailureInNewDocument`

The second slice of binding tests ([#173](https://github.com/saveenr/VisioAutomation/issues/173): `PageCmdletBindingTests`, `ShapeCmdletBindingTests` and `DocumentWindowCmdletBindingTests`) builds everything inside one script and returns plain values (counts, strings, numbers) so that no COM objects cross between the script and the test. The extension methods in [`CmdletScriptExtensions`](../VisioAutomation_2010/VTest.PowerShell/CmdletScriptExtensions.cs) support that: `RunInNewDocument<T>(body)` creates a document, runs the body through `InvokeScriptStrict`, and closes the document without a save prompt; `ExpectFailureInNewDocument(body)` returns the exception from a body that must fail, and `MessageOf` flattens its message chain so a test can look for a phrase such as `Parameter set cannot be resolved` or `Cannot bind parameter 'Orientation'`. Two things these tests rely on: a script run in this runspace never prompts for a missing mandatory parameter (it fails with a binding error instead), and `New-Object` in a script only finds assemblies that are already loaded, so a test class that creates model types touches the assembly in `ClassInitialize`.


#### Metadata tests: `CmdletMetadataTests`

[`CmdletMetadataTests`](../VisioAutomation_2010/VTest.PowerShell/CmdletMetadataTests.cs) checks invariants of **every** cmdlet by reflection, with no Visio and no runspace: all derive from `VisioCmdlet`, all use an approved verb, names are unique, no two parameters in a set share a position number, default parameter sets name a real set. It is the cheap breadth check for the cmdlets that have no behavior tests yet. A cmdlet with a known problem goes in `KnownPositionClashes` with the issue that will fix it; a companion test fails when the entry is no longer needed, so the list cannot go stale. (It found `Format-VisioWindow`, [#290](https://github.com/saveenr/VisioAutomation/issues/290).)

#### Removers and cell setters: `RemoverAndCellsCmdletBindingTests`

The first group of the third slice ([#263](https://github.com/saveenr/VisioAutomation/issues/263)): the cmdlets that remove or overwrite data (`Remove-Visio*`, `Set-VisioShapeCells`, `Set-VisioPageCells`) and their builders. Same script-driven pattern as above. Read results back from Visio inside the script; Visio row names are stable, so after deleting a control row the survivor keeps its original name.

#### Shape, page, application and document operations

The rest of the third slice: `ShapeOperationCmdletBindingTests` ([#293](https://github.com/saveenr/VisioAutomation/issues/293)), `PageOperationCmdletBindingTests` ([#294](https://github.com/saveenr/VisioAutomation/issues/294)) and `ApplicationDocumentCmdletBindingTests` ([#295](https://github.com/saveenr/VisioAutomation/issues/295)). Same pattern, with three things to know:

- `Copy-`, `Join-`, `Export-` and `Format-VisioShape` add their `-Shape` to the current selection ([#314](https://github.com/saveenr/VisioAutomation/issues/314)), and drawing a shape selects it. Run `Select-VisioShape SelectNone` first.
- A test that needs "no application" starts with the `NoApplication` script, which closes whatever is attached. The next `New-VisioDocument` starts a new Visio, so nothing is left running and test order does not matter.
- Files go in a `TempFolder`, which deletes itself.

## Quality gates

### MSTEST0030 enforced as error

The analyzer rule **MSTEST0030** ("Type containing `[TestMethod]` should be marked with `[TestClass]`") is promoted from the MSTest.Analyzers default warning to `error` in [`VisioAutomation_2010/.editorconfig`](../VisioAutomation_2010/.editorconfig).

**Why.** Phase 1 commit `b77a99f0` discovered that 14 test methods (~8% of the suite) had been silently skipped for years because seven test classes deriving from `Framework.VTest` lacked the `[MUT.TestClass]` attribute on the class declaration. MSTest 4.x doesn't inherit `[TestClass]` from a base class, and the build emitted no warning. Promoting MSTEST0030 to error means the regression cannot recur silently — the build fails immediately if any test class with `[TestMethod]` members lacks `[TestClass]`. Especially important once release CI lands; a release pipeline that gates on a test suite which silently shrinks is worse than no pipeline.

The rule excludes `abstract` classes by design, so a `[TestClass]`-less abstract base would not trip it (we don't use abstract base classes in this suite, but it's the documented escape hatch).

### Other MSTest analyzer rules

The other MSTEST00xx rules ship at default severity (mostly warnings). They've found one real issue so far (an `Assert.AreEqual` argument-order swap, fixed alongside the analyzer wiring). If you bump a rule's severity, document the reason in `.editorconfig` so the choice is explainable later.

## Naming conventions

### Test methods

New tests should follow `Subject_Scenario_ExpectedOutcome`:

- `Loader_ConnectorType_DefaultsToCurvedWhenAttributeMissing`
- `DirectedGraph_NodeSizeIsHonored_WhenCellsAlsoSet`
- `Application_UndoScope_NestedInner`
- `GetVisioShape_NoArgs_ReturnsAllShapesOnPage`
- `SetVisioUserDefinedCell_EncodesValueAndPrompt`

Each segment carries information: `Subject` says *what* is under test, `Scenario` says *under what conditions*, `ExpectedOutcome` says *what should happen*. A failure message that includes only the test name should be enough to know roughly what broke.

### Anti-patterns to avoid

- **Numbered suffixes without a scenario hint.** `Path_TestTransitiveClosure0/1/2/3/4`, `Container_Diagram1/2`, `Dom_ConnectShapes2`, solitary `_1` of nothing (`XmlErrorLog_Load_Visio2010_1`). Numbers are fine *after* a descriptive scenario (`OrgChart_FiveNodes` is OK), but `_2` alone is uninformative.
- **"Scenarios" / "Scenario" kitchen-sinks.** `Scripting_Hyperlinks_Scenarios` admits the test does many things in one method — when it fails, the failure tells you nothing about which scenario broke. Split into separately-named tests; one assertion-focused method per scenario.
- **Redundant `Test_` infix.** `Scripting_Test_Resize_Application_Window1` is two redundant words: `Scripting_` is the prefix, every method is a test. Drop both — `Application_ResizeWindow_TaskbarHidden` says more in less.
- **Vague single-word names.** `Basics`, `QueryPage`, `Connect1` — open the body to know what's being verified.
- **Inconsistent prefix within a single file.** Pick one prefix per file (the area or class under test) and stick to it. Mixing `VSD_Load_*` with `XmlErrorLog_Load_*` in the same class is purely historical drift.

### Test files

`<Subject>Tests.cs`. PascalCase, plural `Tests`, no underscores between subject and `Tests`:

- ✅ `BoundingBoxHelperTests.cs`, `ApplicationHelperTests.cs`, `DOM_Tests.cs` (the `DOM_` is the subject; the tail is bare `Tests`).
- ❌ `Path_Test.cs` (singular), `ConnectionPoint_Tests.cs` (extra underscore), `Dom_Text_Tests.cs` (extra underscore).

### Test classes

Match the file name. Marked `[TestClass]` directly on the concrete class — MSTest 4.x doesn't inherit it from `Framework.VTest`, and MSTEST0030 (promoted to error) catches violations at build time. See *Quality gates* above.

## Running

See [BUILDING.md](BUILDING.md) for IDE flow and an invocation covering all four assemblies. Reference assemblies are restored from NuGet. Quick reminders:

- Visio must be installed locally.
- Tests are sequential — don't expect parallel speedup.
- A completed full run should leave **zero new** Visio processes. Compare the process inventory before and after the run; do not terminate unrelated user sessions. Check both assembly and PowerShell class cleanup if tests leave an orphan.
- Interrupted runs (Ctrl-C, debugger detach) can leave orphans behind; close them in Task Manager before re-running, or successive runs may hit file locks on stencils / templates.

## Known gotchas

- **`[TestClass]` doesn't inherit.** Covered above; MSTEST0030 catches this now.
- **`[AssemblyCleanup]` doesn't inherit either.** Each test project needs its own `AssemblyHooks.cs`. (Same MSTest-attribute-inheritance gotcha as above.)
- **Orgchart template filename changed in Visio 2013** (`.vst` → `.vstx`). Tests opening the orgchart stencil version-guard on `app.Version` — see commit `da9bba0a` and `OrgChartStyling.cs`. New tests touching that stencil should follow the same pattern.
