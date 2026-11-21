# Findings: moving the Visio PowerShell module to PowerShell 7

Experiment [#277](https://github.com/saveenr/VisioAutomation/issues/277), run 2026-11-20 on a local branch (`experiment/powershell7`, never pushed). This note is the deliverable; the experiment code is throwaway. It feeds the spike [#249](https://github.com/saveenr/VisioAutomation/issues/249) and the migration [#175](https://github.com/saveenr/VisioAutomation/issues/175).

**Setup:** Windows 11, PowerShell 7.6.10, Windows PowerShell 5.1.26100, .NET SDK 10.0.404 (pinned by `global.json`; SDK 11.0.100 is also installed), live Visio Professional. Module 5.1.0 source.

## Summary

The move is much smaller than expected. The libraries and the cmdlet project compile for `net10.0-windows` **with only project-file edits and no source-code changes**, and the resulting module loaded in PowerShell 7 and ran the cmdlets we tried against live Visio, including a directed-graph draw that goes through MSAGL. Even the **unchanged net472 build imports and runs in PowerShell 7**. The real work is in packaging, tests, the .NET version choice and keeping Windows PowerShell 5.1 supported.

## What happened, step by step

1. **Today's net472 module in PowerShell 7, unchanged: works.** `Import-Module .\Visio.psd1` succeeds in `pwsh` and exports all 64 cmdlets. The net472 assemblies run on .NET 10 through its .NET Framework compatibility. `New-VisioApplication`, `New-VisioDocument`, `Open-VisioDocument`, `Set-VisioText`, `Export-VisioPage` and `Close-VisioApplication` all worked. Caveat: this is an accident of compatibility, not something to ship. Windows PowerShell 5.1 and PowerShell 7 disagree about what the module is (the manifest has no `CompatiblePSEditions`), and the net472 DLLs run in a compatibility mode that can break on any API Microsoft removed.
2. **A `net10.0-windows` build: compiles with zero source errors.** Only the four project files changed (see "Changes that were needed"). Warnings: NU1701 for three packages restored through the .NET Framework fallback (see below).
3. **The net10 module in PowerShell 7: works.** Same tour as step 1, plus `Import-VisioModel` piped to `Out-VisioApplication` for a directed graph (11 shapes drawn). MSAGL runs even though its package is a .NET Framework one.
4. **The net10 module in Windows PowerShell 5.1: does not load.** `Could not load file or assembly 'System.Runtime, Version=10.0.0.0'`. One build cannot serve both hosts, so supporting both means either two builds (multi-targeting) or two modules.
5. **No orphan Visio processes.** Every `New-VisioApplication` in the tours was closed by `Close-VisioApplication`; the only Visio process left was one that existed before the experiment.

## Changes that were needed for the net10 build

All in project files; none in C# source.

- **TargetFramework** to `net10.0-windows` on `VisioAutomation`, `VisioAutomation.Models`, `VisioScripting` and `VisioPowerShell`.
- **Remove the legacy `<Reference Include="System" />` items** (`System`, `System.Core`, `System.Drawing`, `System.Data`, `System.Xml`, `Microsoft.CSharp` and so on). On modern .NET they do not resolve (warnings MSB3243 and MSB3245) and the framework supplies them anyway.
- **`<UseWindowsForms>true</UseWindowsForms>` on `VisioAutomation`.** Without it: `error CS0234: The type or namespace name 'Forms' does not exist in the namespace 'System.Windows'` in `UserInterfaceHelper.cs`. WinForms and `System.Drawing` types are used in four files: `Application/UserInterfaceHelper.cs`, `Extensions/WindowMethods.cs`, `Color/ColorRgb.cs` and `ApplicationCommands.cs`.
- **Drop the `Microsoft.NETFramework.ReferenceAssemblies.net472` package** (not needed off net472).
- **Replace `Microsoft.PowerShell.3.ReferenceAssemblies` with `PowerShellStandard.Library` 5.1.1** in `VisioPowerShell` (and add its version to `Directory.Packages.props`). The compile worked with no code changes.
- **`<CopyLocalLockFileAssemblies>true</CopyLocalLockFileAssemblies>` on `VisioPowerShell`.** Without it the output folder lacks `Microsoft.Msagl.dll`, `GenTreeOps.dll` and the Visio PIA, and `Import-Module` fails with `Could not load file or assembly 'Microsoft.Msagl'`. SDK-style class libraries on modern .NET do not copy NuGet dependencies by default; net472 did.

## Problems and risks found

1. **Target the .NET version PowerShell 7 actually runs on.** PowerShell 7.6.10 runs on **.NET 10.0.15**, not .NET 11. A module built for `net11.0-windows` will not load in it. Today that means `net10.0-windows` (or lower, such as `net8.0-windows` for the older PowerShell 7.4 LTS line). [#175](https://github.com/saveenr/VisioAutomation/issues/175) and the direction notes say ".NET 11"; this needs revisiting, or waiting until a PowerShell 7 build on .NET 11 exists. The repo's `global.json` pins SDK 10, so a `net11` target also fails to build (`NETSDK1045`).
2. **Three dependencies restore only through the .NET Framework fallback (NU1701):** the Visio PIA (`Visio2010.PrimaryInteropAssembly`), `Microsoft.Automatic.Graph.Layout` (MSAGL) and `GenTreeOps`. All three worked at runtime in the tours, but the warning means they are not built for modern .NET and may break on a specific code path we did not exercise. The PIA is the one that matters most: it is COM interop, so test it on every call path (this is what [#249](https://github.com/saveenr/VisioAutomation/issues/249) asks). The experiment did not test events, `Selection`, UI and window methods, or the MSAGL options beyond one graph.
3. **A stray `System.Management.Automation.dll` lands in the module folder.** `PowerShellStandard.Library` is copy-local, so a 5.1 reference assembly is copied next to the module. PowerShell 7 ignored it and loaded its own (7.6.0.500 from `C:\Program Files\PowerShell\7`), but it should be excluded (`PrivateAssets` or `ExcludeAssets`) before anything ships. The same file already appears in today's net472 output.
4. **One build cannot serve both PowerShell hosts** (step 4 above). If Windows PowerShell 5.1 users must keep working, ship net472 and `net10.0-windows` builds: either one module with a per-edition folder layout, or two modules. The repo sets `AppendTargetFrameworkToOutputPath=false`, so a multi-target build would overwrite one TFM's output with the other's; that property has to go (or the output path become per-TFM), and the scripts below must follow.
5. **The manifest needs work.** `Visio.psd1` says `PowerShellVersion = '5.1'` and has no `CompatiblePSEditions`. It still imported in PowerShell 7, but a real PS 7 module needs `CompatiblePSEditions`, the right `PowerShellVersion`, and a decision about `RequiredAssemblies` (the list names `Microsoft.Msagl.dll` and `GenTreeOps.dll`, which have to be present).
6. **Packaging and CI assume the current layout.** `release-psmodule.yml` stages `VisioPowerShell\bin\Release` and checks for four files; `InstallForCurrentUser.ps1` globs `bin\<config>\*.dll`; `scripts\Test-AssemblyMetadata.ps1` runs under Windows PowerShell 5.1 (`shell: powershell`) and reads the built assemblies. All need review for a layout with more than one target. The `msbuild` call on the solution and the `windows-2025-vs2026` runner should handle `net10.0-windows`, but this was not run in CI.
7. **Tests were not moved (not attempted).** `VTest.PowerShell` hosts a runspace using the net472 `Microsoft.PowerShell.3.ReferenceAssemblies` and references net472 projects. Testing the net10 module needs the test projects on `net10.0-windows`, MSTest's .NET adapter, and a runspace host built on `Microsoft.PowerShell.SDK` (PowerShell 7's own hosting package). The test base class `Framework.VTest` and the per-testhost Visio singleton with `[AssemblyCleanup]` would need rechecking. This is the largest piece of real work and was not sized.
8. **Existing `Get-VisioApplication` behavior is unchanged** (returns nothing when only a manually started Visio is running), same in 5.1 and 7. Not a migration issue; noted because it confused the first probe.

## Control: failures that were not PowerShell 7's fault

`New-VisioShape -Master $m -Position ...` failed with `Unresolved Target` in my tour, and `Get-VisioShapeCells -Cells` was a bad parameter. Both were my usage; the identical script gave the same result in Windows PowerShell 5.1 on the unmodified module. Lesson for the real migration: run every check in 5.1 as well and compare, so usage mistakes are not mistaken for porting problems.

## Not tested

- The test suites (see 7), CI, `Publish-VisioPSToGallery.ps1` and `InstallForCurrentUser.ps1`.
- Most of the 64 cmdlets. The tours covered about ten, plus the directed-graph path.
- Visio versions other than the one installed, 32-bit Visio, and Windows PowerShell 5.1 on the net10 build beyond the load failure.
- NetOffice and replacing the PIA ([#158](https://github.com/saveenr/VisioAutomation/issues/158)); out of scope.

## Suggested order for the real migration

1. Decide the target .NET version (finding 1) and whether 5.1 stays supported (finding 4). These two decisions shape everything else.
2. Multi-target the four libraries, with the project-file changes above, and fix the output-path property.
3. Test the PIA, MSAGL and WinForms-touching code paths on the new target against live Visio; this is the real risk.
4. Port the test projects and runspace host (finding 7); run the full suite on both targets.
5. Update the manifest, packaging scripts, `Test-AssemblyMetadata.ps1` and the two release workflows, then do the dry runs.
6. Document the PowerShell 7 support and the version-compatibility tables.

## Reproducing

The experiment branch is local only. Its changes were the four csproj edits and the one `Directory.Packages.props` line above; applying them to a clean checkout and running `dotnet build VisioAutomation_2010\VisioPowerShell\VisioPowerShell.csproj -t:Restore,Build` reproduces the net10 module in `VisioPowerShell\bin\Debug`.
