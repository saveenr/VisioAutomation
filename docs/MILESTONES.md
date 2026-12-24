# MILESTONES.md &mdash; planning by semester

Forward-looking work plan organized by **semester** (calendar year + quarter, e.g. `CY26Q2`). Sits between [`ROADMAP.md`](ROADMAP.md) (high-level phase plan) and [`FUTURES.md`](FUTURES.md) (backlog index, no scheduling).

The semester is the primary planning unit. Each semester maps to a [GitHub milestone](https://github.com/saveenr/VisioAutomation/milestones) of the same name. Themed groupings ("Milestones A, B, C, ...") stay as stable identifiers for *what kind of work* an item is, while the *when* is the semester.

> Done milestones (Phase 1, Phase 2, etc.) are summarized in [`COMPLETED.md`](COMPLETED.md). What follows is forward-looking only.

---

## Guiding principle: improve before audience-reducing changes

Before any change that would reduce the project's reach &mdash; TFM bumps, modern-.NET moves, Visio version baseline shifts &mdash; we prioritize work that makes the *current* audience better served: documentation, convenience features, code quality, testing, maintainability, and addressing user feedback. The reasoning: if anyone later wants to pick up maintenance of an older-Visio or older-.NET fork, they should start from a finished, well-documented, well-tested baseline rather than inheriting a half-renovated codebase.

This principle drives the semester sequencing below. **2026 (CY26Q2 through CY26Q4)** is dedicated to audience-preserving improvements. **2027 onward (CY27Q1+)** is when audience-reducing modernization begins, after the Windows 10 LTSB 2016 mainstream-support sunset (2026-10-13) and after the 2026 priority work is mature.

---

## Status as of 2026-12-22

- **CY26Q2 and CY26Q3 are closed on GitHub.** The other issues still open in CY26Q3 and CY26Q4 moved to 2027 on 2026-12-22; [#172](https://github.com/saveenr/VisioAutomation/issues/172) was finished in CY26Q4 instead. CY26Q4 stays open until the quarter ends.
- **Latest releases:** NuGet 5.1.0 and Visio PowerShell 5.2.0, both on 2026-12-22. NuGet and module version numbers stay divergent ([`futures/releases.md`](futures/releases.md)).
- **Merged but not released:** nothing. The 2026-12-22 releases include everything merged since 2026-11-20; see the 5.1.0 section of [`NuGet/CHANGELOG.md`](../NuGet/CHANGELOG.md) and the 5.2.0 section of the [module changelog](../VisioAutomation_2010/VisioPowerShell/CHANGELOG.md).
- **Milestone B (modernization unlock) landed early,** on 2026-11-01 ([#171](https://github.com/saveenr/VisioAutomation/issues/171), [#174](https://github.com/saveenr/VisioAutomation/issues/174)).
- **2027 plan rearranged on 2026-12-23:** lower-priority work moved out of CY27Q1 and CY27Q2, and CY27Q3 was added.
- **Open issues:** 34: 12 in CY27Q1, 5 in CY27Q2, 6 in CY27Q3 and 11 with no milestone.

---

## Semester schedule

### CY26Q2 &mdash; April&ndash;June 2026 *(complete)*
[GitHub milestone](https://github.com/saveenr/VisioAutomation/milestone/2) &mdash; due 2026-06-30 &mdash; 14 of 14 closed.

**Theme:** Kick off audience-preserving improvements. Delivered: the PSVA and VisioBot3000 scoping reviews ([#149](https://github.com/saveenr/VisioAutomation/issues/149), [#150](https://github.com/saveenr/VisioAutomation/issues/150)), the portfolio audit Phase H1 ([#152](https://github.com/saveenr/VisioAutomation/issues/152)), the tests-need-Visio decision ([#153](https://github.com/saveenr/VisioAutomation/issues/153)), the version compatibility tables ([#161](https://github.com/saveenr/VisioAutomation/issues/161)), the Models docs ([#132](https://github.com/saveenr/VisioAutomation/issues/132)), the coverage audit ([#154](https://github.com/saveenr/VisioAutomation/issues/154)), and the triage pass ([#151](https://github.com/saveenr/VisioAutomation/issues/151)). [#163](https://github.com/saveenr/VisioAutomation/issues/163) was listed here and has since moved several times and is now in CY27Q1.

### CY26Q3 &mdash; July&ndash;September 2026 *(complete)*
[GitHub milestone](https://github.com/saveenr/VisioAutomation/milestone/3) &mdash; due 2026-09-30 &mdash; 10 of 10 closed, after the unfinished items moved out.

**Theme:** Execute on the May 2026 cmdlet-ergonomics shortlist; close the docs and test decisions that block later work. Closed: [#131](https://github.com/saveenr/VisioAutomation/issues/131), [#156](https://github.com/saveenr/VisioAutomation/issues/156), [#173](https://github.com/saveenr/VisioAutomation/issues/173), [#176](https://github.com/saveenr/VisioAutomation/issues/176), [#177](https://github.com/saveenr/VisioAutomation/issues/177), [#178](https://github.com/saveenr/VisioAutomation/issues/178), [#181](https://github.com/saveenr/VisioAutomation/issues/181), [#182](https://github.com/saveenr/VisioAutomation/issues/182), [#184](https://github.com/saveenr/VisioAutomation/issues/184), [#191](https://github.com/saveenr/VisioAutomation/issues/191).

**Moved to 2027:** [#162](https://github.com/saveenr/VisioAutomation/issues/162) and [#164](https://github.com/saveenr/VisioAutomation/issues/164) to CY27Q1, [#133](https://github.com/saveenr/VisioAutomation/issues/133) to CY27Q2 (all 2026-12-22); [#157](https://github.com/saveenr/VisioAutomation/issues/157) to CY27Q1 (2026-11-20).

### CY26Q4 &mdash; October&ndash;December 2026 *(current)*
[GitHub milestone](https://github.com/saveenr/VisioAutomation/milestone/1) &mdash; due 2026-12-31 &mdash; the unfinished items moved out.

**Theme:** Improve the current line as much as possible before the end of the year: docs, testing, and settling the public Models and facade API before more docs are written against it.

| Delivered | Themed milestone | Issue |
|---|---|---|
| Box layout removed ([`decisions/box-layout-removed.md`](decisions/box-layout-removed.md)); shipped in NuGet 5.0.0 | I | [#218](https://github.com/saveenr/VisioAutomation/issues/218) |
| Form page model and the `client.Developer` group removed ([`decisions/form-page-model-internal.md`](decisions/form-page-model-internal.md), [`decisions/developer-commands-removed.md`](decisions/developer-commands-removed.md)); shipped in NuGet 5.0.0 | I | [#220](https://github.com/saveenr/VisioAutomation/issues/220) |
| Unreleased (`next`) docs variant, and the docs for the 5.0.0 / 5.1.0 changes | E | [#238](https://github.com/saveenr/VisioAutomation/issues/238), [#267](https://github.com/saveenr/VisioAutomation/issues/267) |
| Doc samples: compile-only checking is sufficient ([`decisions/doc-sample-checking.md`](decisions/doc-sample-checking.md)) | E | [#155](https://github.com/saveenr/VisioAutomation/issues/155) |
| Throw tests no longer depend on test order | F | [#190](https://github.com/saveenr/VisioAutomation/issues/190) |
| Cmdlet-binding tests for removers and cell setters | F | [#263](https://github.com/saveenr/VisioAutomation/issues/263) |
| Cmdlet-binding tests for shape, page, application and document operations, plus `LockCommands` and `LayerCommands` tests (pulled in from CY27Q1) | F | [#293](https://github.com/saveenr/VisioAutomation/issues/293), [#294](https://github.com/saveenr/VisioAutomation/issues/294), [#295](https://github.com/saveenr/VisioAutomation/issues/295) |
| Docs: `New-VisioShapeCells` / `New-VisioPageCells` `-Count` return one list (docs fix; behavior unchanged; pulled in from CY27Q1) | D | [#291](https://github.com/saveenr/VisioAutomation/issues/291) |
| `Format-VisioWindow` can set the window rectangle without a zoom; shipped in module 5.2.0 | D | [#290](https://github.com/saveenr/VisioAutomation/issues/290) |
| Directed graph XML: per-edge master and stencil, document-level styling, more hyperlink attributes; shipped in NuGet 5.1.0 | I | [#299](https://github.com/saveenr/VisioAutomation/issues/299), [#301](https://github.com/saveenr/VisioAutomation/issues/301), [#303](https://github.com/saveenr/VisioAutomation/issues/303) |
| Bugs found by the new cmdlet tests: `-Shape` and the current selection, `-Verbose` and warning options, `Copy-VisioPage` across documents, `Open-VisioDocument -Original` and relative paths, errors with no Visio attached; shipped in NuGet 5.1.0 and module 5.2.0 | D | [#314](https://github.com/saveenr/VisioAutomation/issues/314), [#315](https://github.com/saveenr/VisioAutomation/issues/315), [#316](https://github.com/saveenr/VisioAutomation/issues/316), [#317](https://github.com/saveenr/VisioAutomation/issues/317), [#318](https://github.com/saveenr/VisioAutomation/issues/318) |
| Automated check of the PowerShell cmdlet docs (`scripts/Test-CmdletDocs.ps1`) | E | [#172](https://github.com/saveenr/VisioAutomation/issues/172) |

**Moved to 2027 on 2026-12-22:** [#163](https://github.com/saveenr/VisioAutomation/issues/163), [#183](https://github.com/saveenr/VisioAutomation/issues/183), [#223](https://github.com/saveenr/VisioAutomation/issues/223) to CY27Q1; [#236](https://github.com/saveenr/VisioAutomation/issues/236), [#300](https://github.com/saveenr/VisioAutomation/issues/300), [#302](https://github.com/saveenr/VisioAutomation/issues/302), [#304](https://github.com/saveenr/VisioAutomation/issues/304) to CY27Q2. The new logo ([#196](https://github.com/saveenr/VisioAutomation/issues/196)) was planned here but never had a GitHub milestone; it is now unscheduled (see "Beyond CY27Q3").

### CY27Q1 &mdash; January&ndash;March 2027
[GitHub milestone](https://github.com/saveenr/VisioAutomation/milestone/4) &mdash; due 2027-03-31 &mdash; 4 closed early, 12 open on GitHub, 4 of them owner account tasks.

**Theme:** Settle the decisions the CY27Q2 major release depends on, add the non-breaking improvements, and finish the identity transition.

**Order that matters:**

1. [#279](https://github.com/saveenr/VisioAutomation/issues/279) (which .NET and PowerShell versions) comes first, because it shapes [#249](https://github.com/saveenr/VisioAutomation/issues/249) and [#175](https://github.com/saveenr/VisioAutomation/issues/175).
2. [#183](https://github.com/saveenr/VisioAutomation/issues/183) is decided this quarter. The methods chosen for removal have to ship as `[Obsolete]` in a minor release before the CY27Q2 major release can remove them ([`decisions/visioscripting-public-api.md`](decisions/visioscripting-public-api.md)).
3. [#157](https://github.com/saveenr/VisioAutomation/issues/157) (docs location) is decided before [#147](https://github.com/saveenr/VisioAutomation/issues/147) (GitBook move), so the docs move only once.
4. [#146](https://github.com/saveenr/VisioAutomation/issues/146) (repo move) includes updating the nuget.org Trusted Publishing policy, which names the current owner and repo ([`futures/identity.md`](futures/identity.md)).

| Item | Themed milestone | Issue |
|---|---|---|
| Decide which .NET and PowerShell versions the next module line supports (net10 vs net11, keep Windows PowerShell 5.1?); shapes the rest of #175. From the PowerShell 7 experiment ([`futures/powershell7-experiment.md`](futures/powershell7-experiment.md)) | C | [#279](https://github.com/saveenr/VisioAutomation/issues/279) |
| Finish the .NET spike: test what the PowerShell 7 experiment left open (events, selection, window methods, the wider cmdlet set) and build both targets from one checkout. The experiment ([`futures/powershell7-experiment.md`](futures/powershell7-experiment.md)) found that the existing PIA worked in everything it tried and that all 360 tests at the time passed on .NET 11. Time-boxed, throwaway branch; no NetOffice | C | [#249](https://github.com/saveenr/VisioAutomation/issues/249) |
| `VisioScripting` methods with no callers: decide which, if any, to deprecate or remove (undecided as of 2026-12-22; some may stay for good, so nothing is marked `[Obsolete]`) | B | [#183](https://github.com/saveenr/VisioAutomation/issues/183) (moved from CY26Q4) |
| `Connect-VisioShape` pipeline parameter set (see the note below) | D | [#163](https://github.com/saveenr/VisioAutomation/issues/163) (moved from CY26Q4) |
| Decide: long-term docs location (gates the docs restructure) | E | [#157](https://github.com/saveenr/VisioAutomation/issues/157) (moved from CY26Q3 on 2026-11-20) |
| Migrate GitHub repo to SevenPens-owned account | A | [#146](https://github.com/saveenr/VisioAutomation/issues/146) (moved from CY26Q4) |
| Migrate gitbook spaces to SevenPens-owned hosting | A | [#147](https://github.com/saveenr/VisioAutomation/issues/147) (moved from CY26Q4) |
| ~~Stop copying a stand-in `System.Management.Automation.dll` into the module folder~~ Done 2026-11-21 in [PR #285](https://github.com/saveenr/VisioAutomation/pull/285); an independent review found two low-severity compatibility cases (scripts that load the file by path, builds that compiled against it) and kept the change, with a migration note in the changelog ([PR #287](https://github.com/saveenr/VisioAutomation/pull/287), review on [#286](https://github.com/saveenr/VisioAutomation/issues/286)) | C | [#283](https://github.com/saveenr/VisioAutomation/issues/283) |
| `client.Model` draw methods, safe improvements: argument checks, verbose logging, per-column and per-row table sizes (shipped 2026-12-22 in NuGet 5.1.0) | I | [#223](https://github.com/saveenr/VisioAutomation/issues/223) (moved from CY26Q4) |
| Phase 5b: in-repo URL rewrite (single commit after #146 + #147 land) | A | (no issue; one-shot commit) |
| Retire unused `VisioAutomation` PSGallery co-owner account | A | [#148](https://github.com/saveenr/VisioAutomation/issues/148) (moved from CY26Q4) |
| Open NuGet support case to declassify the `saveenr` account | A | [#179](https://github.com/saveenr/VisioAutomation/issues/179) (moved from CY26Q4) |
| Decide `ContainerLayout` (draws plain rectangles; the `ContainerMaster` option is never read) | I | [#221](https://github.com/saveenr/VisioAutomation/issues/221) (moved from CY26Q4 on 2026-11-21) |
| Draw a single directed graph onto the current page; `Out-VisioApplication` takes one graph layout | I | [#198](https://github.com/saveenr/VisioAutomation/issues/198), [#199](https://github.com/saveenr/VisioAutomation/issues/199) (moved from CY26Q4 on 2026-11-21) |

**Note on #163.** It was parked behind #164 (`PSCmdlet` versus `Cmdlet`) because its tests failed in the test runspace with `CommandTarget: application does not match doc.application`. That failure looks like the two-Client mismatch from #190, which no longer reproduces (#190 closed 2026-11-20). So #163 may be doable without #164; confirm that first, and if it still needs `ParameterSetName` detection, bring #164 (unscheduled since 2026-12-23) back into the plan and do it first.

### CY27Q2 &mdash; April&ndash;June 2027
[GitHub milestone](https://github.com/saveenr/VisioAutomation/milestone/5) &mdash; due 2027-06-30 &mdash; 5 open.

**Theme:** One major release: the modern .NET and PowerShell 7 move together with the breaking API changes, so consumers take one breaking upgrade. It also carries the removals decided in [#183](https://github.com/saveenr/VisioAutomation/issues/183) (CY27Q1), once they have shipped as `[Obsolete]` in a minor release. The .NET version below follows the [#279](https://github.com/saveenr/VisioAutomation/issues/279) decision.

| Item | Themed milestone | Issue |
|---|---|---|
| Move the libraries to .NET 11 and add a PowerShell 7 module (multi-target alongside net472 if the CY27Q1 spike allows); [#175](https://github.com/saveenr/VisioAutomation/issues/175) was retitled for this on 2026-11-20 | C | [#175](https://github.com/saveenr/VisioAutomation/issues/175) |
| Retarget `VSamples`, `VSamples.Docs` and `VPlayground` so the solution builds on the modern .NET line | C | [#280](https://github.com/saveenr/VisioAutomation/issues/280) |
| Packaging and CI for a modern .NET / PowerShell 7 module (manifest, scripts, workflows, Release builds) | C | [#281](https://github.com/saveenr/VisioAutomation/issues/281) |
| Replace the obsolete serialization constructor in `AutomationException` (SYSLIB0051; public type, check for breakage) | C | [#282](https://github.com/saveenr/VisioAutomation/issues/282) |
| `client.Model` draw methods, breaking and behavior-changing cleanup: page sizing, zoom, return values, removing the old names (split from #223 on 2026-12-22) | I | [#310](https://github.com/saveenr/VisioAutomation/issues/310) |

### CY27Q3 &mdash; July&ndash;September 2027
[GitHub milestone](https://github.com/saveenr/VisioAutomation/milestone/6) &mdash; due 2027-09-30 &mdash; 6 open.

**Theme:** New features after the major release: cmdlets, directed graph XML, and the Visio-PIAs repo decision.

| Item | Themed milestone | Issue |
|---|---|---|
| Phase A scoping: PSVA candidate cmdlets | D | [#162](https://github.com/saveenr/VisioAutomation/issues/162) (moved from CY26Q3) |
| Directed graph XML format, remaining gaps (parent issue): renderer choice ([#300](https://github.com/saveenr/VisioAutomation/issues/300)) and cells outside `ShapeCells` ([#302](https://github.com/saveenr/VisioAutomation/issues/302)) each need a design decision first; the XSD or attribute table ([#304](https://github.com/saveenr/VisioAutomation/issues/304)) comes last | I | [#236](https://github.com/saveenr/VisioAutomation/issues/236) (all moved from CY26Q4) |
| Decide: consolidate Visio-PIAs source into this repo | H | [#180](https://github.com/saveenr/VisioAutomation/issues/180) |

### Beyond CY27Q3

Items pending but not yet semester-assigned:
- **Visio 2013 baseline** (unscheduled 2026-12-23): the audit of Visio-2010-only paths ([#159](https://github.com/saveenr/VisioAutomation/issues/159)), the branding decision ([#160](https://github.com/saveenr/VisioAutomation/issues/160)) and the migration itself (no issue yet). It would reduce the audience, and nothing planned depends on it.
- **`PSCmdlet` investigation** ([#164](https://github.com/saveenr/VisioAutomation/issues/164), unscheduled 2026-12-23). It comes back if [#163](https://github.com/saveenr/VisioAutomation/issues/163) turns out to need it.
- **Troubleshooting page for the .NET gitbook** ([#133](https://github.com/saveenr/VisioAutomation/issues/133), unscheduled 2026-12-23). It waits for real user reports to build on.
- **Experiments** (outside the plan; they happen only if something forces them or there is spare capacity): ShapeSheet query ergonomics, LINQ and other shapes ([#170](https://github.com/saveenr/VisioAutomation/issues/170), no milestone), research into other layout algorithms beyond our own and MSAGL ([#251](https://github.com/saveenr/VisioAutomation/issues/251), no milestone), whether MCP support is worth adding ([#255](https://github.com/saveenr/VisioAutomation/issues/255), no milestone), whether single-file `.cs` apps (`dotnet run file.cs`) could carry the doc samples ([#250](https://github.com/saveenr/VisioAutomation/issues/250), no milestone; a 2026-11-20 probe showed it works with limits, so it is parked for a later experiment), and the NetOffice investigation below.
- **Long-term investigation: replace the Visio PIA with NetOffice / NetOfficeFw** ([#158](https://github.com/saveenr/VisioAutomation/issues/158), retitled and milestone removed 2026-11-20). Not part of the plan. It stays on the back burner until something forces it, for example the existing Visio PIA not working on modern .NET.
- **New logo** ([#196](https://github.com/saveenr/VisioAutomation/issues/196), refresh and XAR to SVG; no milestone). [#80](https://github.com/saveenr/VisioAutomation/issues/80) ruled that branding belongs with the identity transition (Milestone A), so consider it alongside [#146](https://github.com/saveenr/VisioAutomation/issues/146) and [#147](https://github.com/saveenr/VisioAutomation/issues/147).
- Documentation work past the CY26Q4 burst &mdash; continuous into 2027 as items come up.
- Visio repo portfolio audit Phase H2 (per-repo retire / merge / maintain decisions). Opportunistic.

---

## Themed milestones (the *what kind of work* axis)

The semester schedule above is the *when*. The themed milestones below are the *what kind of work*. Each item in the schedule is tagged with a milestone letter so you can read by theme. Each milestone may span multiple semesters.

### Milestone A &mdash; Identity transition complete
**Theme:** Finish the dev-team identity transition from `Saveen` / `saveenr` to `SevenPens`.

**User impact:** Old hosting URLs keep resolving via redirects; new canonical URLs live under `SevenPens`-owned hosting. No broken bookmarks, no consumer disruption.

**Semesters:** CY27Q1 (moved from CY26Q4 on 2026-11-20 so 2026 can go to improving the current line). The new logo ([#196](https://github.com/saveenr/VisioAutomation/issues/196)) is unscheduled; [#80](https://github.com/saveenr/VisioAutomation/issues/80) tied branding to this milestone, so consider it alongside the moves.

**Items:** see CY27Q1 schedule above. Detail in [`futures/identity.md`](futures/identity.md).

### Milestone B &mdash; Modernization unlock
**Theme:** Bump shipping-lib TFMs from .NET Framework 4.5.2 to 4.7.2, move dev to VS 2026, clear longstanding deprecation / version-hygiene cruft.

**User impact:** *Audience-reducing.* Minimum supported .NET Framework rises from 4.5.2 to 4.7.2 &mdash; affects only consumers on pre-1803 Windows, which leave mainstream support October 2026. Modern IDE tooling, faster builds, cleaner manifest metadata.

**Semesters:** CY27Q1 (target window). Gated on the Windows 10 LTSB 2016 sunset 2026-10-13.

**Status (2026-11-20): done, ahead of schedule.** The TFM bump and the move to VS 2026 shipped on 2026-11-01 in NuGet 4.0.0 and Visio PowerShell 5.0.0 ([#171](https://github.com/saveenr/VisioAutomation/issues/171), [#174](https://github.com/saveenr/VisioAutomation/issues/174)). The manifest cleanups and Release builds landed earlier ([#177](https://github.com/saveenr/VisioAutomation/issues/177), [#178](https://github.com/saveenr/VisioAutomation/issues/178), [#181](https://github.com/saveenr/VisioAutomation/issues/181)). Only [#183](https://github.com/saveenr/VisioAutomation/issues/183), the `VisioScripting` dead-method removal, remains under this theme.

**Items:** see CY27Q1 schedule above. Detail in [`futures/build-and-code.md`](futures/build-and-code.md) and [`futures/releases.md`](futures/releases.md).

### Milestone C &mdash; Modern .NET (multi-target)
**Theme:** Move to .NET 11 and add a PowerShell 7 module, after the feature, test and docs work on the current line. Direction set 2026-11-20, prompted by Microsoft's announcement that PowerShell 7 will ship with the next release of Windows. Replacing the Visio PIA with NetOffice / NetOfficeFw is **not** part of this milestone; it is a long-term investigation (see "Beyond CY27Q3"). C# 14 features are also held back until the libraries target modern .NET (decision 2026-11-20), so none are adopted in 2026.

**User impact:** Modern C# features and better modern-.NET performance become available. Existing `net472` consumers are unaffected if the libraries multi-target. Windows PowerShell 5.1 users of VisioPS keep the `net472` build; PowerShell 7+ users get the .NET 11 build. If multi-targeting turns out not to work, the fallback is a separate new line with a maintenance branch for the current one. Windows PowerShell 5.1 stays in use for a long time, so the current line keeps getting bug fixes.

**Semesters:** CY27Q1 (the version decision [#279](https://github.com/saveenr/VisioAutomation/issues/279), then the rest of the spike [#249](https://github.com/saveenr/VisioAutomation/issues/249)) &rarr; CY27Q2 (implementation). Sequenced after Milestone B.

**Items:** see CY27Q1 and CY27Q2 schedules above. Detail in [`futures/build-and-code.md`](futures/build-and-code.md).

### Milestone D &mdash; Cmdlet ergonomics
**Theme:** Adopt the good ideas from sibling community PowerShell-for-Visio projects (VisioBot3000, PSVA) plus the `EncodeValues` simplification.

**User impact:** Friendlier authoring for VisioPS users &mdash; nickname registry, block-style nesting for containers, bulk shape operations, custom-property authoring without manual `EncodeValues()`. Limited to the items the May 2026 scoping review picks; rest stays in backlog.

**Semesters:** CY26Q2 (review) &rarr; CY27Q1 ([#163](https://github.com/saveenr/VisioAutomation/issues/163)) &rarr; CY27Q3 (new cmdlet designs, [#162](https://github.com/saveenr/VisioAutomation/issues/162)).

**Items:** see CY27Q1 and CY27Q3 schedules above. Detail in [`futures/build-and-code.md`](futures/build-and-code.md).

### Milestone E &mdash; Documentation completeness
**Theme:** Close documentation gaps on user-facing gitbooks and in-repo dev guides. Includes the long-running policy decisions about *where* docs live and *what* is public.

**User impact:** Easier onboarding for new contributors and consumers; fewer "had to read the source" moments. Reference docs cover the surface that users actually program against.

**Semesters:** CY26Q3 (concentrated burst &mdash; the existing docs issues + the location/public-API decisions). Continuous through CY26Q4 and into 2027 as items come up.

**Items:** see the CY27Q1 schedule and "Beyond CY27Q3" above. Detail in [`futures/docs.md`](futures/docs.md).

**Plus longer-running items not yet semester-assigned** (will be picked up as bandwidth allows):
- Restructure user-docs repos &mdash; gated on the docs-location decision ([#157](https://github.com/saveenr/VisioAutomation/issues/157)).
- Keep CHANGELOGs current (process item, not a one-shot).
- **Visio version &harr; PIA mapping reference page** &mdash; new doc page explaining the version-number table (Visio 2010 = 14, 2013 = 15, ...) and where to get each PIA. Couples to the [`Visio-PIAs`](https://github.com/saveenr/Visio-PIAs) sibling repo.

### Milestone F &mdash; Test infrastructure
**Theme:** Modernize the test suite and address the live-Visio dependency that currently keeps tests off CI.

**User impact:** More reliable releases (catch regressions in CI rather than at publish time); contributor onboarding without a Visio install for the test buckets that don't actually need one.

**Semesters:** CY26Q2 (design-decision write-up) &rarr; CY26Q3 (coverage audit) &rarr; CY26Q4+ (implementation as bandwidth allows).

**Items:** see the CY26Q2, CY26Q4 and CY27Q1 schedules above. Detail in [`futures/build-and-code.md`](futures/build-and-code.md) and [`futures/tests.md`](futures/tests.md). The "tests need a live Visio" rule that gates CI today is now formalized in [`decisions/tests-need-visio.md`](decisions/tests-need-visio.md). The no-Visio test split has *de facto* started: [`ManifestTests`](../VisioAutomation_2010/VTest.PowerShell/ManifestTests.cs) and [`XmlErrorLogTests`](../VisioAutomation_2010/VTest/Core/Application/XmlErrorLogTests.cs) are existing examples of the no-Visio bucket; the planned tagging work to turn the implicit split explicit is part of this milestone.

### Milestone G &mdash; Visio 2013 baseline migration
**Theme:** Move the codebase's baseline Visio version from 2010 to 2013.

**User impact:** *Audience-reducing.* Consumers still on Visio 2010 (released 2010, mainstream support ended 2015, extended support ended 2020) would no longer see new releases. Visio 2013+ users get access to capabilities the 2013-era Visio API added.

**Semesters:** unscheduled since 2026-12-23 (was CY27Q1 and CY27Q2).

**Items:** see "Beyond CY27Q3" above.

### Milestone H &mdash; Visio repo portfolio audit
**Theme:** Take stock of the broader Visio-related repo portfolio. Make each repo's status visible; decide what to retire / merge / maintain.

**User impact:** Visitors to any of the 9 sibling repos can tell at a glance whether it's active. Reduces "is this still maintained?" friction. Cleanup of dormant repos shrinks reader surface area.

**Semesters:** CY26Q2 (Phase H1: index + per-repo READMEs). CY26Q3+ for Phase H2 (per-repo retire/merge/maintain decisions, opportunistic).

**Status (2026-11-20):** Phase H1 is done ([#152](https://github.com/saveenr/VisioAutomation/issues/152) closed 2026-05-08). Phase H2 is unscheduled; the one open piece is [#180](https://github.com/saveenr/VisioAutomation/issues/180) (consolidate Visio-PIAs), in CY27Q3. `visio-templates` was deleted, so the list below has one fewer live repo.

**Items:** see CY26Q2 schedule. Phase H2 not yet scheduled to a specific semester. Repos in scope:

- [`saveenr/VisioAutomation`](https://github.com/saveenr/VisioAutomation) (this repo) &mdash; primary, active.
- [`saveenr/VisioAutomation2007`](https://github.com/saveenr/VisioAutomation2007)
- [`saveenr/VisioAutomation.VDX`](https://github.com/saveenr/VisioAutomation.VDX)
- [`saveenr/Visio-PIAs`](https://github.com/saveenr/Visio-PIAs)
- [`saveenr/visio-templates`](https://github.com/saveenr/visio-templates)
- [`saveenr/visio-reference`](https://github.com/saveenr/visio-reference)
- [`saveenr/Visio-Power-Tools`](https://github.com/saveenr/Visio-Power-Tools)
- [`saveenr/Visio-Export-Pages-To-Docs`](https://github.com/saveenr/Visio-Export-Pages-To-Docs)
- [`saveenr/Visio-Font-Compare`](https://github.com/saveenr/Visio-Font-Compare)
- [`saveenr/Visio-Code-Samples`](https://github.com/saveenr/Visio-Code-Samples)

### Milestone I &mdash; Models and facade API cleanup *(new, 2026-11-20)*
**Theme:** Settle the public surface of `VisioAutomation.Models` and the `client.Model` draw methods. About 20 defects in this area were fixed on 2026-10-01 (#197 through #232); the questions they exposed are design decisions, not bugs, and several docs pages describe behavior that a decision may change.

**User impact:** Consumers of the diagram models get a smaller, consistent surface. Some outcomes may remove or reshape public types ([#221](https://github.com/saveenr/VisioAutomation/issues/221) `ContainerLayout`; [#218](https://github.com/saveenr/VisioAutomation/issues/218), the Box layout, and [#220](https://github.com/saveenr/VisioAutomation/issues/220), the form page model, were removed on 2026-11-20), which is a compatibility decision under the [`VisioScripting` public-API contract](decisions/visioscripting-public-api.md) and the changelog rules.

**Semesters:** CY26Q4 for the first three sub-issues of [#236](https://github.com/saveenr/VisioAutomation/issues/236) (#299, #301, #303, done); CY27Q1 for [#198](https://github.com/saveenr/VisioAutomation/issues/198), [#199](https://github.com/saveenr/VisioAutomation/issues/199), [#221](https://github.com/saveenr/VisioAutomation/issues/221) and [#223](https://github.com/saveenr/VisioAutomation/issues/223); CY27Q2 for [#310](https://github.com/saveenr/VisioAutomation/issues/310), split from #223; CY27Q3 for the rest of #236 (#300, #302, #304). The type decisions [#218](https://github.com/saveenr/VisioAutomation/issues/218) and [#220](https://github.com/saveenr/VisioAutomation/issues/220) were taken together on 2026-11-20; the docs side of each is listed in [`futures/docs.md`](futures/docs.md).

**Items:** see the CY26Q4, CY27Q1, CY27Q2 and CY27Q3 schedules above.

---

## Triage backlog (handled in [#151](https://github.com/saveenr/VisioAutomation/issues/151), CY26Q2)

> **All resolved as of 2026-11-20.** [#82](https://github.com/saveenr/VisioAutomation/issues/82) was fixed and closed on 2026-05-07, and [#117](https://github.com/saveenr/VisioAutomation/issues/117) was closed on 2026-10-01, which also closed [#151](https://github.com/saveenr/VisioAutomation/issues/151). The notes below are the original 2026-05-07 outcomes, kept for the record.

Older issues triaged on 2026-05-07. Per-issue rationale in [#151's decision comment](https://github.com/saveenr/VisioAutomation/issues/151#issuecomment-4401101627). Summary of outcomes:

- [#80](https://github.com/saveenr/VisioAutomation/issues/80) &mdash; New logo. **Closed as not-planned** (any branding work belongs in Axis 5, CY26Q4).
- [#82](https://github.com/saveenr/VisioAutomation/issues/82) &mdash; Size + Cells on directed graph node. **Real bug, fix in flight on a branch this session.** Milestoned to CY26Q2; closes when the fix lands on master.
- [#102](https://github.com/saveenr/VisioAutomation/issues/102) &mdash; Problem creating shape from template. **Closed as completed** (both questions answered in-thread on 2026-05-06).
- [#105](https://github.com/saveenr/VisioAutomation/issues/105) &mdash; directed-graph layout/direction umbrella. **Closed as completed** (sub-items shipped in NuGet 3.0.0; docs page live).
- [#117](https://github.com/saveenr/VisioAutomation/issues/117) &mdash; Custom-properties on directed graph. **Open, revisit ~2026-05-27.** Fix shipped in [Visio PowerShell 4.7.0](https://github.com/saveenr/VisioAutomation/releases/tag/VisioPS_4.7.0) on 2026-05-06; awaiting reporter confirmation.

---

## Updating this doc

- When a milestone item lands, move it from this doc to [`COMPLETED.md`](COMPLETED.md) (or strike it through here if the semester is mid-flight).
- When a proposed semester slips, move the item to a later semester in this doc and re-tag the GitHub issue's milestone.
- When a new item arrives, decide its semester first (when does it land?), then its themed milestone (what kind of work is it?). Add to the semester schedule and tag the issue accordingly.
- Add new semesters as the long-term picture clarifies. CY27Q4 and beyond aren't yet structured here; they will be when the current 2027 work matures enough to forecast.
- The targets here are not commitments to consumers &mdash; release notes and CHANGELOGs are the authoritative "what's shipped when" record. This doc is internal planning.
- The guiding principle (improve before audience-reducing changes) governs sequencing. If a future change bumps a 2027+ item earlier, the principle should be revisited at the same time, not silently overruled.
