using System.Linq;
using MUT = Microsoft.VisualStudio.TestTools.UnitTesting;

namespace VTest.PowerShell
{
    // Fourth slice of #173, second group (#294): Copy-, Export-, Measure- and Select-VisioPage.
    [MUT.TestClass]
    public class PageOperationCmdletBindingTests
    {
        private static readonly VisioPSSession Session = new VisioPSSession();

        [MUT.ClassCleanup]
        public static void ClassCleanup()
        {
            try { PageOperationCmdletBindingTests.Session.Cmd_Close_VisioApplication(true); }
            catch (System.Exception) { }
            PageOperationCmdletBindingTests.Session.CleanUp();
        }

        // -- Copy-VisioPage --

        [MUT.TestMethod]
        public void CopyVisioPage_NoArguments_DuplicatesTheActivePageAndMakesItActive()
        {
            var results = PageOperationCmdletBindingTests.Session.RunInNewDocument<string>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) +
                "$q = Copy-VisioPage; " +
                "\"$(@(Get-VisioPage).Count)|$($q.Shapes.Count)|$((Get-VisioPage -ActivePage).ID -eq $q.ID)\"");
            MUT.Assert.AreEqual("2|2|True", results.Single());
        }

        [MUT.TestMethod]
        public void CopyVisioPage_Page_DuplicatesThatPageNotTheActiveOne()
        {
            var results = PageOperationCmdletBindingTests.Session.RunInNewDocument<string>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) +
                "$p = Get-VisioPage -ActivePage; $blank = New-VisioPage; Select-VisioPage $blank; " +
                "$q = Copy-VisioPage -Page $p; \"$(@(Get-VisioPage).Count)|$($q.Shapes.Count)\"");
            MUT.Assert.AreEqual("3|2", results.Single());
        }

        [MUT.TestMethod]
        public void CopyVisioPage_KeepsThePageSize()
        {
            var results = PageOperationCmdletBindingTests.Session.RunInNewDocument<string>(
                "$p = Get-VisioPage -ActivePage; Format-VisioPage -Width 5 -Height 4; $q = Copy-VisioPage -Page $p; " +
                "$m = Measure-VisioPage -Page $q; \"$($m.PageWidth)x$($m.PageHeight)\"");
            MUT.Assert.AreEqual("5x4", results.Single());
        }

        [MUT.TestMethod]
        public void CopyVisioPage_ToDocument_AddsThePageToTheOtherDocument()
        {
            var results = PageOperationCmdletBindingTests.Session.RunInNewDocument<string>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) +
                "$p = Get-VisioPage -ActivePage; $other = New-VisioDocument; " +
                "try { Select-VisioDocument $doc; $q = Copy-VisioPage -Page $p -ToDocument $other; " +
                "\"$($other.Pages.Count)|$($q.Shapes.Count)|$($q.Document.Name -eq $other.Name)|$($doc.Pages.Count)\" } " +
                "finally { Close-VisioDocument -Document $other }");
            MUT.Assert.AreEqual("2|2|True|1", results.Single());
        }

        [MUT.TestMethod]
        public void CopyVisioPage_ToDocument_SourceDocumentNotActive_CopiesAndKeepsTheActiveDocument()
        {
            // the new document is the active one, and the source page is not its document's active page (#316)
            var results = PageOperationCmdletBindingTests.Session.RunInNewDocument<string>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) +
                "$p = Get-VisioPage -ActivePage; $blank = New-VisioPage; Select-VisioPage $blank; $other = New-VisioDocument; " +
                "try { $q = Copy-VisioPage -Page $p -ToDocument $other; " +
                "$active = (Get-VisioDocument -ActiveDocument).Name -eq $other.Name; Select-VisioDocument $doc; " +
                "\"$($other.Pages.Count)|$($q.Shapes.Count)|$($doc.Pages.Count)|$active|$((Get-VisioPage -ActivePage).ID -eq $blank.ID)\" } " +
                "finally { Close-VisioDocument -Document $other }");
            MUT.Assert.AreEqual("2|2|2|True|True", results.Single());
        }

        [MUT.TestMethod]
        public void CopyVisioPage_PageOfAnInactiveDocument_DuplicatesItThereAndMakesItActive()
        {
            var results = PageOperationCmdletBindingTests.Session.RunInNewDocument<string>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) +
                "$p = Get-VisioPage -ActivePage; $other = New-VisioDocument; " +
                "try { $q = Copy-VisioPage -Page $p; $now = Get-VisioPage -ActivePage; " +
                "\"$($doc.Pages.Count)|$($q.Shapes.Count)|$($other.Pages.Count)|$($now.Document.Name -eq $doc.Name -and $now.ID -eq $q.ID)\" } " +
                "finally { Close-VisioDocument -Document $other }");
            MUT.Assert.AreEqual("2|2|1|True", results.Single());
        }

        [MUT.TestMethod]
        public void CopyVisioPage_ToItsOwnDocument_Fails()
        {
            var ex = PageOperationCmdletBindingTests.Session.ExpectFailureInNewDocument("Copy-VisioPage -ToDocument $doc");
            MUT.StringAssert.Contains(CmdletScriptExtensions.MessageOf(ex), "dest doc is same");
        }

        // -- Measure-VisioPage --

        [MUT.TestMethod]
        public void MeasureVisioPage_PageArray_ReturnsOneRecordPerPageInOrder()
        {
            var results = PageOperationCmdletBindingTests.Session.RunInNewDocument<string>(
                "$p1 = Get-VisioPage; $p2 = New-VisioPage -Width 5 -Height 4; $m = @(Measure-VisioPage -Page $p2, $p1); " +
                "\"$($m.Count)|$($m[0].PageID -eq $p2.ID)|$($m[1].PageID -eq $p1.ID)|$($m[0].PageWidth)x$($m[0].PageHeight)\"");
            MUT.Assert.AreEqual("2|True|True|5x4", results.Single());
        }

        [MUT.TestMethod]
        public void MeasureVisioPage_NoArguments_MeasuresTheActivePage()
        {
            var results = PageOperationCmdletBindingTests.Session.RunInNewDocument<bool>(
                "New-VisioPage | Out-Null; $m = @(Measure-VisioPage); $m.Count -eq 1 -and $m[0].PageID -eq (Get-VisioPage -ActivePage).ID");
            MUT.Assert.IsTrue(results.Single());
        }

        // -- Select-VisioPage --

        [MUT.TestMethod]
        public void SelectVisioPage_PageIsPositional_MakesItActive()
        {
            var results = PageOperationCmdletBindingTests.Session.RunInNewDocument<bool>(
                "$p1 = Get-VisioPage; $p2 = New-VisioPage; Select-VisioPage $p2; Select-VisioPage $p1; (Get-VisioPage -ActivePage).ID -eq $p1.ID");
            MUT.Assert.IsTrue(results.Single());
        }

        [MUT.TestMethod]
        public void SelectVisioPage_WithoutAPage_ReportsTheMissingMandatoryParameter()
        {
            var ex = PageOperationCmdletBindingTests.Session.ExpectFailureInNewDocument("Select-VisioPage");
            MUT.StringAssert.Contains(CmdletScriptExtensions.MessageOf(ex), "Page");
        }

        [MUT.TestMethod]
        public void SelectVisioPage_NullPage_FailsValidation()
        {
            var ex = PageOperationCmdletBindingTests.Session.ExpectFailureInNewDocument("Select-VisioPage $null");
            MUT.StringAssert.Contains(CmdletScriptExtensions.MessageOf(ex), "Page");
        }

        // -- Export-VisioPage --

        [MUT.TestMethod]
        public void ExportVisioPage_FilenameIsPositional_ExportsTheActivePage()
        {
            using (var folder = new TempFolder())
            {
                PageOperationCmdletBindingTests.Session.RunInNewDocument<object>(
                    CmdletScriptExtensions.Rect("$a", 0, 0) + "Export-VisioPage '" + folder.File("page.png") + "'");
                var bytes = System.IO.File.ReadAllBytes(folder.File("page.png"));
                CollectionStartsWith(new byte[] { 0x89, 0x50, 0x4E, 0x47 }, bytes);
            }
        }

        [MUT.TestMethod]
        public void ExportVisioPage_Page_ExportsThatPageNotTheActiveOne()
        {
            using (var folder = new TempFolder())
            {
                PageOperationCmdletBindingTests.Session.RunInNewDocument<object>(
                    CmdletScriptExtensions.Rect("$a", 0, 0) +
                    "$a.Text = 'FindMe'; $p = Get-VisioPage -ActivePage; New-VisioPage | Out-Null; " +
                    "Export-VisioPage -Filename '" + folder.File("page.svg") + "' -Page $p");
                MUT.StringAssert.Contains(System.IO.File.ReadAllText(folder.File("page.svg")), "FindMe");
            }
        }

        private static void CollectionStartsWith(byte[] expected, byte[] actual)
        {
            MUT.CollectionAssert.AreEqual(expected, actual.Take(expected.Length).ToArray());
        }

        [MUT.TestMethod]
        public void ExportVisioPage_EmptyFilename_FailsValidation()
        {
            var ex = PageOperationCmdletBindingTests.Session.ExpectFailureInNewDocument("Export-VisioPage ''");
            MUT.StringAssert.Contains(CmdletScriptExtensions.MessageOf(ex), "Filename");
        }
    }
}
