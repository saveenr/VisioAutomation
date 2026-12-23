using System.Linq;
using MUT = Microsoft.VisualStudio.TestTools.UnitTesting;

namespace VTest.PowerShell
{
    // Fourth slice of #173, third group (#295): the application and document lifecycle cmdlets, plus
    // Import-VisioModel, Get-VisioClient and New-VisioPoint.
    // Tests that close the application always leave the session without one; the next New-VisioDocument
    // starts a new one, so the tests do not depend on each other's order.
    [MUT.TestClass]
    public class ApplicationDocumentCmdletBindingTests
    {
        private static readonly VisioPSSession Session = new VisioPSSession();

        [MUT.ClassCleanup]
        public static void ClassCleanup()
        {
            try { ApplicationDocumentCmdletBindingTests.Session.Cmd_Close_VisioApplication(true); }
            catch (System.Exception) { }
            ApplicationDocumentCmdletBindingTests.Session.CleanUp();
        }

        // -- New-, Test- and Close-VisioApplication --

        // Starts from no application, so nothing is left running when New-VisioApplication attaches a new one.
        private const string NoApplication = "if (Test-VisioApplication) { Close-VisioApplication }; ";

        [MUT.TestMethod]
        public void VisioApplication_NewThenClose_IsReportedByTestVisioApplication()
        {
            var results = ApplicationDocumentCmdletBindingTests.Session.InvokeScriptStrict<string>(
                NoApplication +
                "$before = Test-VisioApplication; $output = @(New-VisioApplication).Count; $during = Test-VisioApplication; " +
                "Close-VisioApplication; \"$before|$output|$during|$(Test-VisioApplication)\"");
            MUT.Assert.AreEqual("False|0|True|False", results.Single());
        }

        [MUT.TestMethod]
        public void CloseVisioApplication_WithAnUnsavedDocument_ClosesWithoutAsking()
        {
            var results = ApplicationDocumentCmdletBindingTests.Session.InvokeScriptStrict<bool>(
                NoApplication +
                "New-VisioApplication; New-VisioDocument | Out-Null; New-VisioShape -Rectangle (New-VisioRectangle 0 0 1 1) | Out-Null; " +
                "Close-VisioApplication; Test-VisioApplication");
            MUT.Assert.IsFalse(results.Single());
        }

        [MUT.TestMethod]
        public void CloseVisioApplication_NothingRunning_WritesAWarning()
        {
            var results = ApplicationDocumentCmdletBindingTests.Session.InvokeScriptStrict<string>(
                NoApplication + "Close-VisioApplication -WarningVariable w -WarningAction SilentlyContinue; " +
                "\"$(@($w).Count)|$($w[0])|$(Test-VisioApplication)\"");
            MUT.Assert.AreEqual("1|There is no Visio Application to stop|False", results.Single());
        }

        // -- Messages from the client all cmdlets share follow the running cmdlet (#315) --

        [MUT.TestMethod]
        public void Verbose_AfterOtherCmdletsRan_FollowsTheRunningCmdlet()
        {
            // $quiet runs after a verbose cmdlet and $loud after a quiet one, so neither can pass by
            // inheriting the settings of the cmdlet before it
            var results = ApplicationDocumentCmdletBindingTests.Session.RunInNewDocument<string>(
                "$first = @(Test-VisioDocument -Verbose 4>&1).Count; $quiet = @(Test-VisioDocument 4>&1).Count; " +
                "$loud = @(Test-VisioDocument -Verbose 4>&1).Count; \"$($first -gt 1)|$quiet|$($loud -gt 1)\"");
            MUT.Assert.AreEqual("True|1|True", results.Single());
        }

        [MUT.TestMethod]
        public void Verbose_OnOneCmdletInAPipeline_DoesNotAffectTheOther()
        {
            var results = ApplicationDocumentCmdletBindingTests.Session.RunInNewDocument<string>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) +
                "$loud = @(Get-VisioShape -Verbose 4>&1 | ForEach-Object { Test-VisioDocument | Out-Null; $_ } | " +
                "Where-Object { $_ -is [System.Management.Automation.VerboseRecord] }).Count; " +
                "$quiet = @(Get-VisioShape | ForEach-Object { Test-VisioDocument -Verbose 4>&1 | Out-Null; $_ }).Count; " +
                "\"$($loud -gt 0)|$quiet\"");
            MUT.Assert.AreEqual("True|2", results.Single());
        }

        // -- With no application attached (#318) --

        [MUT.TestMethod]
        public void TestVisioDocument_NoApplication_ReturnsFalse()
        {
            var results = ApplicationDocumentCmdletBindingTests.Session.InvokeScriptStrict<bool>(NoApplication + "Test-VisioDocument");
            MUT.Assert.IsFalse(results.Single());
        }

        [MUT.DataTestMethod]
        [MUT.DataRow("Undo-VisioApplication")]
        [MUT.DataRow("Redo-VisioApplication")]
        public void UndoAndRedoVisioApplication_NoApplication_SayThereIsNoApplication(string cmdlet)
        {
            var results = ApplicationDocumentCmdletBindingTests.Session.InvokeScriptStrict<string>(
                NoApplication + "try { " + cmdlet + "; 'no error' } catch { $_.Exception.Message }");
            MUT.StringAssert.Contains(results.Single(), "No Visio Application available");
        }

        // -- Undo-VisioApplication and Redo-VisioApplication --

        [MUT.TestMethod]
        public void UndoAndRedoVisioApplication_RevertAndReapplyTheLastChange()
        {
            var results = ApplicationDocumentCmdletBindingTests.Session.RunInNewDocument<string>(
                CmdletScriptExtensions.Rect("$a", 0, 0) +
                "Set-VisioText 'x' -Shape $a; Undo-VisioApplication; $undone = $a.Text; Redo-VisioApplication; \"$undone|$($a.Text)\"");
            MUT.Assert.AreEqual("|x", results.Single());
        }

        // -- Test-VisioDocument --

        [MUT.TestMethod]
        public void TestVisioDocument_ReportsWhetherADrawingIsOpen()
        {
            var results = ApplicationDocumentCmdletBindingTests.Session.InvokeScriptStrict<string>(
                NoApplication +
                "New-VisioApplication; $before = Test-VisioDocument; $d = New-VisioDocument; $during = Test-VisioDocument; " +
                "Close-VisioDocument -Document $d; \"$before|$during|$(Test-VisioDocument)\"");
            MUT.Assert.AreEqual("False|True|False", results.Single());
        }

        // -- Select-VisioDocument --

        [MUT.TestMethod]
        public void SelectVisioDocument_DocumentIsPositional_MakesItActive()
        {
            var results = ApplicationDocumentCmdletBindingTests.Session.RunInNewDocument<string>(
                "$other = New-VisioDocument; try { $before = (Get-VisioDocument -ActiveDocument).Name -eq $doc.Name; Select-VisioDocument $doc; " +
                "\"$before|$((Get-VisioDocument -ActiveDocument).Name -eq $doc.Name)\" } finally { Close-VisioDocument -Document $other }");
            MUT.Assert.AreEqual("False|True", results.Single());
        }

        [MUT.TestMethod]
        public void SelectVisioDocument_WithoutADocument_ReportsTheMissingMandatoryParameter()
        {
            var ex = ApplicationDocumentCmdletBindingTests.Session.ExpectFailureInNewDocument("Select-VisioDocument");
            MUT.StringAssert.Contains(CmdletScriptExtensions.MessageOf(ex), "Document");
        }

        // -- Close-VisioDocument --

        [MUT.TestMethod]
        public void CloseVisioDocument_DocumentArray_ClosesJustThose()
        {
            var results = ApplicationDocumentCmdletBindingTests.Session.RunInNewDocument<string>(
                "$d1 = New-VisioDocument; $d2 = New-VisioDocument; $n1 = $d1.Name; $n2 = $d2.Name; Close-VisioDocument -Document $d1, $d2; " +
                "$names = @(Get-VisioDocument | ForEach-Object { $_.Name }); \"$($names -contains $n1)|$($names -contains $n2)|$($names -contains $doc.Name)\"");
            MUT.Assert.AreEqual("False|False|True", results.Single());
        }

        [MUT.TestMethod]
        public void CloseVisioDocument_NoArguments_ClosesTheActiveDocument()
        {
            var results = ApplicationDocumentCmdletBindingTests.Session.RunInNewDocument<string>(
                "$d1 = New-VisioDocument; $n1 = $d1.Name; Close-VisioDocument; " +
                "$names = @(Get-VisioDocument | ForEach-Object { $_.Name }); \"$($names -contains $n1)|$($names -contains $doc.Name)\"");
            MUT.Assert.AreEqual("False|True", results.Single());
        }

        // -- Save-VisioDocument and Open-VisioDocument --

        [MUT.TestMethod]
        public void SaveVisioDocument_Filename_ThenWithoutFilename_SavesToTheSameFile()
        {
            using (var folder = new TempFolder())
            {
                var results = ApplicationDocumentCmdletBindingTests.Session.RunInNewDocument<string>(
                    CmdletScriptExtensions.Rect("$a", 0, 0) +
                    "Save-VisioDocument '" + folder.File("d.vsdx") + "'; $first = $doc.Saved; $a.Text = 'x'; $changed = $doc.Saved; " +
                    "Save-VisioDocument; \"$first|$changed|$($doc.Saved)|$($doc.FullName)\"");
                MUT.Assert.AreEqual("True|False|True|" + folder.File("d.vsdx"), results.Single(), true);
                MUT.Assert.IsTrue(System.IO.File.Exists(folder.File("d.vsdx")));
            }
        }

        [MUT.TestMethod]
        public void SaveVisioDocument_Document_SavesThatDocumentNotTheActiveOne()
        {
            using (var folder = new TempFolder())
            {
                var results = ApplicationDocumentCmdletBindingTests.Session.RunInNewDocument<string>(
                    "$other = New-VisioDocument; try { Save-VisioDocument -Filename '" + folder.File("d.vsdx") + "' -Document $doc; " +
                    "\"$($doc.Name)|$($other.Path)\" } finally { Close-VisioDocument -Document $other }");
                MUT.Assert.AreEqual("d.vsdx|", results.Single(), true);
            }
        }

        [MUT.TestMethod]
        public void OpenVisioDocument_Drawing_ReturnsADocumentWithItsShapes()
        {
            using (var folder = new TempFolder())
            {
                var results = ApplicationDocumentCmdletBindingTests.Session.RunInNewDocument<int>(
                    CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) +
                    "Save-VisioDocument '" + folder.File("d.vsdx") + "'; $o = Open-VisioDocument '" + folder.File("d.vsdx") + "'; " +
                    "try { $o.Pages[1].Shapes.Count } finally { Close-VisioDocument -Document $o }");
                MUT.Assert.AreEqual(2, results.Single());
            }
        }

        // Saves $doc with one rectangle to d.vsdx in the folder, closes it, and runs body, which opens $o
        private static string RunWithSavedDrawing(TempFolder folder, string body)
        {
            return ApplicationDocumentCmdletBindingTests.Session.RunInNewDocument<string>(
                "$file = '" + folder.File("d.vsdx") + "'; $o = $null; $d = New-VisioDocument; " + CmdletScriptExtensions.Rect("$a", 0, 0) +
                "Save-VisioDocument $file; Close-VisioDocument -Document $d; " +
                "try { " + body + " } finally { if ($o) { Close-VisioDocument -Document $o } }").Single();
        }

        [MUT.TestMethod]
        public void OpenVisioDocument_WithoutOriginal_OpensAnUnsavedCopy()
        {
            using (var folder = new TempFolder())
            {
                var result = RunWithSavedDrawing(folder, "$o = Open-VisioDocument $file; \"$($o.Path)|$($o.Name -eq 'd.vsdx')\"");
                MUT.Assert.AreEqual("|False", result);
            }
        }

        [MUT.TestMethod]
        public void OpenVisioDocument_Original_OpensTheFileSoThatSavingChangesIt()
        {
            using (var folder = new TempFolder())
            {
                var result = RunWithSavedDrawing(folder,
                    "$o = Open-VisioDocument $file -Original; $same = $o.FullName -eq $file; " +
                    CmdletScriptExtensions.Rect("$b", 3, 0) + "Save-VisioDocument; Close-VisioDocument -Document $o; $o = $null; " +
                    "$o = Open-VisioDocument $file; \"$same|$($o.Pages[1].Shapes.Count)\"");
                MUT.Assert.AreEqual("True|2", result);
            }
        }

        [MUT.TestMethod]
        public void OpenVisioDocument_OriginalStencil_OpensItForEditing()
        {
            using (var folder = new TempFolder())
            {
                var result = ApplicationDocumentCmdletBindingTests.Session.RunInNewDocument<string>(
                    "$file = '" + folder.File("s.vssx") + "'; $s = New-VisioDocument; Save-VisioDocument $file -Document $s; Close-VisioDocument -Document $s; " +
                    "$o = Open-VisioDocument $file -Original; try { \"$($o.FullName -eq $file)|$($o.ReadOnly)\" } finally { $o.Close() }").Single();
                MUT.Assert.AreEqual("True|0", result);
            }
        }

        [MUT.DataTestMethod]
        [MUT.DataRow("")]
        [MUT.DataRow(" -Original")]
        public void OpenVisioDocument_RelativePath_UsesThePowerShellLocation(string option)
        {
            using (var folder = new TempFolder())
            {
                var result = RunWithSavedDrawing(folder,
                    "Push-Location (Split-Path $file); try { $o = Open-VisioDocument 'd.vsdx'" + option + "; \"$($o.Pages[1].Shapes.Count)\" } finally { Pop-Location }");
                MUT.Assert.AreEqual("1", result);
            }
        }

        [MUT.TestMethod]
        public void OpenVisioDocument_OriginalMissingFile_SaysTheFileDoesNotExist()
        {
            var ex = ApplicationDocumentCmdletBindingTests.Session.ExpectFailureInNewDocument("Open-VisioDocument 'C:\\no_such_folder\\none.vsdx' -Original");
            MUT.StringAssert.Contains(CmdletScriptExtensions.MessageOf(ex), "does not exist");
        }

        [MUT.TestMethod]
        public void OpenVisioDocument_StencilExtension_OpensItAsAStencil()
        {
            var results = ApplicationDocumentCmdletBindingTests.Session.RunInNewDocument<bool>(
                "(Open-VisioDocument 'basic_u.vss').Type -eq [Microsoft.Office.Interop.Visio.VisDocumentTypes]::visTypeStencil");
            MUT.Assert.IsTrue(results.Single());
        }

        [MUT.TestMethod]
        public void OpenVisioDocument_MissingFile_SaysTheFileDoesNotExist()
        {
            var ex = ApplicationDocumentCmdletBindingTests.Session.ExpectFailureInNewDocument("Open-VisioDocument 'C:\\no_such_folder\\none.vsdx'");
            MUT.StringAssert.Contains(CmdletScriptExtensions.MessageOf(ex), "does not exist");
        }

        [MUT.TestMethod]
        public void OpenVisioDocument_EmptyFilename_FailsValidation()
        {
            var ex = ApplicationDocumentCmdletBindingTests.Session.ExpectFailureInNewDocument("Open-VisioDocument ''");
            MUT.StringAssert.Contains(CmdletScriptExtensions.MessageOf(ex), "Filename");
        }

        // -- Import-VisioModel --

        private static string ImportedTypeName(string xml)
        {
            using (var folder = new TempFolder())
            {
                System.IO.File.WriteAllText(folder.File("model.xml"), xml);
                return ApplicationDocumentCmdletBindingTests.Session.InvokeScriptStrict<string>(
                    "(Import-VisioModel '" + folder.File("model.xml") + "').GetType().Name").Single();
            }
        }

        [MUT.TestMethod]
        public void ImportVisioModel_DirectedGraph_ReturnsADirectedGraphDocument()
        {
            const string xml =
                "<directedgraph><page><renderoptions usedynamicconnectors='true' scalingfactor='20'/><shapes>" +
                "<shape id='n1' label='A' stencil='basic_u.vss' master='Rectangle'/></shapes><connectors/></page></directedgraph>";
            MUT.Assert.AreEqual("DirectedGraphDocument", ImportedTypeName(xml));
        }

        [MUT.TestMethod]
        public void ImportVisioModel_OrgChart_ReturnsAnOrgChartDocument()
        {
            MUT.Assert.AreEqual("OrgChartDocument", ImportedTypeName("<orgchart><shape id='1' name='A'/></orgchart>"));
        }

        [MUT.TestMethod]
        public void ImportVisioModel_UnknownRootElement_Fails()
        {
            try
            {
                ImportedTypeName("<foo/>");
            }
            catch (System.Management.Automation.RuntimeException ex)
            {
                MUT.StringAssert.StartsWith(ex.ErrorRecord.FullyQualifiedErrorId, "VisioAutomation.ImportVisioModel.UnknownRootElement,");
                return;
            }

            MUT.Assert.Fail("Expected Import-VisioModel to fail for an unknown root element");
        }

        [MUT.TestMethod]
        public void ImportVisioModel_MissingFile_WritesAnErrorAndReturnsNothing()
        {
            var results = ApplicationDocumentCmdletBindingTests.Session.InvokeScript<string>(
                "$m = Import-VisioModel 'C:\\no_such_folder\\none.xml' -ErrorVariable e -ErrorAction SilentlyContinue; " +
                "\"$($null -eq $m)|$($e[0].FullyQualifiedErrorId.Split(',')[0])\"");
            MUT.Assert.AreEqual("True|FILE_NOT_FOUND", results.Single());
        }

        // -- Get-VisioClient and New-VisioPoint --

        [MUT.TestMethod]
        public void GetVisioClient_ReturnsTheClientTheCmdletsShare()
        {
            var results = ApplicationDocumentCmdletBindingTests.Session.RunInNewDocument<string>(
                "$client = Get-VisioClient; " +
                "\"$($client.GetType().FullName)|$($client.Application.GetApplication().ActiveDocument.Name -eq $doc.Name)\"");
            MUT.Assert.AreEqual("VisioScripting.Client|True", results.Single());
        }

        [MUT.TestMethod]
        public void NewVisioPoint_XAndYArePositional()
        {
            var results = ApplicationDocumentCmdletBindingTests.Session.InvokeScriptStrict<string>("$p = New-VisioPoint 1.5 -2; \"$($p.X)|$($p.Y)\"");
            MUT.Assert.AreEqual("1.5|-2", results.Single());
        }

        [MUT.TestMethod]
        public void NewVisioPoint_WithoutY_ReportsTheMissingMandatoryParameter()
        {
            var ex = ApplicationDocumentCmdletBindingTests.Session.ExpectFailureInNewDocument("New-VisioPoint 1");
            MUT.StringAssert.Contains(CmdletScriptExtensions.MessageOf(ex), "Y");
        }
    }
}
