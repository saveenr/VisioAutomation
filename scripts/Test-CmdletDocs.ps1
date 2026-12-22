<#
.SYNOPSIS
    Checks that the Visio PowerShell docs match the cmdlets and parameters in the module.

.DESCRIPTION
    Reads a checkout of VisioPowerShellDocs and compares it with the built module. It needs no
    running Visio, because it never runs a cmdlet. It reports:

      * a cmdlet with no page of its own that is not listed in cmdlets/other-cmdlets.md either,
      * a page or list entry for a cmdlet the module does not have,
      * a parameter table or Syntax section that misses a parameter, or lists one that does not exist,
      * a parameter table whose Type or Required column does not match the module,
      * a PowerShell code block that does not parse,
      * a code block that uses a Visio cmdlet or parameter the module does not have,
      * a mention of a cmdlet, in running text, that the module does not have,
      * a cmdlet page that is not in SUMMARY.md, so readers cannot navigate to it,
      * a cmdlet missing from basics/list-of-all-cmdlets.md.

    A cmdlet's page is the one whose first heading is exactly the cmdlet's name. File names are not
    used. The two history pages (documentation-changes.md and developer-info/release-history.md) are
    skipped, because they name old cmdlets on purpose.

    What this does not check: whether an example does the right thing, positional arguments,
    combinations of parameters, or wrong explanations. See docs/decisions/doc-sample-checking.md.

    Run it in a new PowerShell process. Importing the module locks its DLLs until the process ends.

.PARAMETER DocsPath
    Path to a checkout of VisioPowerShellDocs. Check out the branch that matches the module: next for
    the current source, the published branch for the released module.

.PARAMETER ModuleManifest
    Path to Visio.psd1. The default is the local Release build.

.EXAMPLE
    powershell.exe -NoProfile -File scripts\Test-CmdletDocs.ps1 -DocsPath ..\VisioPowerShellDocs
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string] $DocsPath,

    [string] $ModuleManifest
)

Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'

if (-not $ModuleManifest) {
    $ModuleManifest = Join-Path (Split-Path $PSScriptRoot -Parent) 'VisioAutomation_2010\VisioPowerShell\bin\Release\Visio.psd1'
}
if (-not (Test-Path $ModuleManifest)) { throw "Module manifest not found: $ModuleManifest. Build the solution first." }

$docsRoot = (Resolve-Path $DocsPath).ProviderPath
$listPage = 'cmdlets/other-cmdlets.md'
$allPage = 'basics/list-of-all-cmdlets.md'
$historyPages = @('documentation-changes.md', 'developer-info/release-history.md')
# Old cmdlet names that a page mentions on purpose, for example to say what the cmdlet is called now.
$formerNames = @('Get-VisioScriptingClient')
if (-not (Test-Path (Join-Path $docsRoot $listPage))) { throw "$docsRoot does not look like a VisioPowerShellDocs checkout: $listPage is missing." }

$problems = New-Object System.Collections.Generic.List[string]
function Add-Problem([string] $page, [int] $line, [string] $message) { $problems.Add(('{0}:{1}: {2}' -f $page, $line, $message)) }

# --- the module: cmdlet name -> its own (not common) parameters
$module = Import-Module (Resolve-Path $ModuleManifest).ProviderPath -PassThru -Force
$commonNames = @([System.Management.Automation.PSCmdlet]::CommonParameters) + @([System.Management.Automation.PSCmdlet]::OptionalCommonParameters)
$cmdlets = @{}
foreach ($command in (Get-Command -Module $module.Name -CommandType Cmdlet)) {
    $parameters = @{}
    foreach ($p in $command.Parameters.Values) {
        if ($commonNames -contains $p.Name) { continue }
        $required = @($p.ParameterSets.Values | Where-Object { $_.IsMandatory }).Count -gt 0
        $parameters[$p.Name] = [pscustomobject]@{ Type = $p.ParameterType; Required = $required }
    }
    $cmdlets[$command.Name] = $parameters
}
if ($cmdlets.Count -eq 0) { throw 'The module exports no cmdlets.' }

$cmdletName = '[A-Z][a-z]+-Visio[A-Za-z]+'

function Get-TypeName([type] $type) {
    if ($type.IsArray) { return (Get-TypeName $type.GetElementType()) + '[]' }
    $inner = [Nullable]::GetUnderlyingType($type)
    if ($inner) { return (Get-TypeName $inner) }
    return $type.Name
}

# A parameter can be shortened to any prefix that matches one parameter, like PowerShell allows.
function Test-ParameterName([string] $cmdlet, [string] $name) {
    $known = @($cmdlets[$cmdlet].Keys) + $commonNames
    if ($known -contains $name) { return $true }
    return @($known | Where-Object { $_.StartsWith($name, [StringComparison]::OrdinalIgnoreCase) }).Count -eq 1
}

function Compare-ParameterNames([string] $page, [int] $line, [string] $cmdlet, [string[]] $documented, [string] $where) {
    foreach ($name in $documented) {
        if (-not $cmdlets[$cmdlet].ContainsKey($name) -and $commonNames -notcontains $name) {
            Add-Problem $page $line "$where lists -$name, which $cmdlet does not have"
        }
    }
    foreach ($name in ($cmdlets[$cmdlet].Keys | Sort-Object)) {
        if ($documented -notcontains $name) { Add-Problem $page $line "$where is missing -$name of $cmdlet" }
    }
}

function Test-CodeBlock([string] $page, [int] $firstLine, [string] $code) {
    $tokens = $null; $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseInput($code, [ref] $tokens, [ref] $errors)
    foreach ($e in $errors) { Add-Problem $page ($firstLine + $e.Extent.StartLineNumber - 1) "the code block does not parse: $($e.Message)" }

    $commands = $ast.FindAll({ param($node) $node -is [System.Management.Automation.Language.CommandAst] }, $true)
    foreach ($c in $commands) {
        $name = $c.GetCommandName()
        if (-not $name -or $name -notmatch "^$cmdletName`$") { continue }
        $line = $firstLine + $c.Extent.StartLineNumber - 1
        # An unknown cmdlet is reported by the check on cmdlet mentions, which also reads code blocks.
        if (-not $cmdlets.ContainsKey($name)) { continue }
        foreach ($element in $c.CommandElements) {
            if ($element -is [System.Management.Automation.Language.CommandParameterAst] -and -not (Test-ParameterName $name $element.ParameterName)) {
                Add-Problem $page ($firstLine + $element.Extent.StartLineNumber - 1) "the example uses -$($element.ParameterName), which $name does not have"
            }
        }
    }
}

# --- the docs
$pageOf = @{}      # cmdlet -> page
$listed = @{}      # cmdlet -> line in the list page
$pageCount = 0; $blockCount = 0
foreach ($md in (Get-ChildItem -Path $docsRoot -Recurse -Filter '*.md')) {
    $page = $md.FullName.Substring($docsRoot.Length).TrimStart('\', '/') -replace '\\', '/'
    if ($page -match '(^|/)\.' -or $historyPages -contains $page) { continue }
    $pageCount++

    $lines = [System.IO.File]::ReadAllText($md.FullName) -split "\r?\n"
    $cmdlet = $null; $section = ''; $fence = $null; $sawHeading = $false
    $columns = $null; $tableLine = 0; $tableNames = @()
    $syntaxLine = 0; $syntaxText = ''

    for ($i = 0; $i -lt $lines.Count; $i++) {
        $text = $lines[$i]; $number = $i + 1

        foreach ($m in [regex]::Matches($text, "(?<![\w-])$cmdletName(?![\w-]|\.ps1)")) {
            if (-not $cmdlets.ContainsKey($m.Value) -and $formerNames -notcontains $m.Value) { Add-Problem $page $number "there is no cmdlet named $($m.Value)" }
        }

        if ($null -ne $fence) {
            if ($text -match '^\s*```\s*$') {
                $code = $block -join "`n"
                if ($fence -eq 'powershell') {
                    if ($cmdlet -and $section -eq 'Syntax') {
                        # Syntax blocks use <Type> and [optional] notation, so they are not valid PowerShell.
                        if (-not $syntaxLine) { $syntaxLine = $blockLine }
                        $syntaxText += "`n" + $code
                    }
                    else { $blockCount++; Test-CodeBlock $page $blockLine $code }
                }
                $fence = $null
            }
            else { $block += $text }
            continue
        }

        if ($text -match '^\s*```\s*(\S*)') { $fence = $Matches[1].ToLowerInvariant(); $block = @(); $blockLine = $number + 1; continue }

        if ($text -match '^(#+)\s+(.*?)\s*$') {
            $level = $Matches[1].Length; $title = $Matches[2]
            if (-not $sawHeading) {
                $sawHeading = $true
                if ($cmdlets.ContainsKey($title)) {
                    $cmdlet = $title
                    if ($pageOf.ContainsKey($cmdlet)) { Add-Problem $page $number "$cmdlet already has a page: $($pageOf[$cmdlet])" }
                    $pageOf[$cmdlet] = $page
                }
            }
            elseif ($level -le 2) { $section = $title }
            continue
        }

        if ($page -eq $listPage -and $text -match "^\|\s*``($cmdletName)``\s*\|") { $listed[$Matches[1]] = $number }

        if ($cmdlet -and $section -eq 'Parameters' -and $text -match '^\|') {
            $cells = @($text.Trim().Trim('|') -split '(?<!\\)\|' | ForEach-Object { $_.Trim() })
            if ($cells[0] -eq 'Parameter') { $columns = $cells; $tableLine = $number; continue }
            if ($null -eq $columns -or $cells[0] -match '^:?-+:?$') { continue }

            foreach ($m in [regex]::Matches($cells[0], '`-(\w+)`')) {
                $name = $m.Groups[1].Value
                $tableNames += $name
                if (-not $cmdlets[$cmdlet].ContainsKey($name)) { continue }
                $actual = $cmdlets[$cmdlet][$name]

                $column = [array]::IndexOf($columns, 'Type')
                if ($column -ge 0 -and $column -lt $cells.Count) {
                    $documentedType = $cells[$column].Trim('`')
                    $actualType = Get-TypeName $actual.Type
                    if ($documentedType -ne $actualType) { Add-Problem $page $number "-$name is documented as $documentedType, but it is $actualType" }
                }

                $column = [array]::IndexOf($columns, 'Required')
                if ($column -ge 0 -and $column -lt $cells.Count) {
                    $documentedRequired = $cells[$column] -match '^Yes'
                    if ($documentedRequired -ne $actual.Required) { Add-Problem $page $number "-$name is documented as Required '$($cells[$column])', but mandatory is $($actual.Required)" }
                }
            }
        }
    }

    if ($null -ne $fence) { Add-Problem $page $blockLine 'the code block is never closed' }

    if ($cmdlet) {
        if ($tableLine) { Compare-ParameterNames $page $tableLine $cmdlet $tableNames 'the parameter table' }
        elseif ($cmdlets[$cmdlet].Count -gt 0) { Add-Problem $page 1 "$cmdlet has parameters, but the page has no parameter table" }

        if ($syntaxLine) {
            $withoutTypes = $syntaxText -replace '(?m)#.*$', '' -replace '<[^>]*>', ''
            $names = @([regex]::Matches($withoutTypes, '(?<![\w-])-([A-Za-z]\w*)') | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique)
            Compare-ParameterNames $page $syntaxLine $cmdlet $names 'the Syntax section'
        }
        else { Add-Problem $page 1 "$cmdlet has no Syntax section" }
    }
}

$summary = [System.IO.File]::ReadAllText((Join-Path $docsRoot 'SUMMARY.md'))
$allText = [System.IO.File]::ReadAllText((Join-Path $docsRoot $allPage))
foreach ($name in ($cmdlets.Keys | Sort-Object)) {
    if ($allText -notmatch "(?<![\w-])$name(?![\w-])") { Add-Problem $allPage 1 "$name is missing from the list" }
    if ($pageOf.ContainsKey($name) -and -not $summary.Contains("($($pageOf[$name]))")) { Add-Problem 'SUMMARY.md' 1 "the page of $name is missing: $($pageOf[$name])" }

    if (-not $pageOf.ContainsKey($name) -and -not $listed.ContainsKey($name)) {
        Add-Problem $listPage 1 "$name has no page and is not listed here"
    }
    elseif ($pageOf.ContainsKey($name) -and $listed.ContainsKey($name)) {
        Add-Problem $listPage $listed[$name] "$name is listed as having no page, but it has one: $($pageOf[$name])"
    }
}

Write-Host ("Module {0}: {1} cmdlets. Docs: {2} pages, {3} cmdlet pages, {4} listed without a page, {5} code blocks." -f $module.Version, $cmdlets.Count, $pageCount, $pageOf.Count, $listed.Count, $blockCount)
if ($problems.Count) {
    Write-Host "$($problems.Count) problem(s):"
    $problems | ForEach-Object { Write-Host "  $_" }
    exit 1
}
Write-Host 'OK: the cmdlet docs match the module.'
