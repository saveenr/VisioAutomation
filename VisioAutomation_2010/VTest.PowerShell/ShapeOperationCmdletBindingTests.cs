using System.Linq;
using MUT = Microsoft.VisualStudio.TestTools.UnitTesting;

namespace VTest.PowerShell
{
    // Fourth slice of #173, first group (#293): Copy-, Join-, Split-, Test- and Measure-VisioShape,
    // Set-VisioText and New-VisioContainer.
    [MUT.TestClass]
    public class ShapeOperationCmdletBindingTests
    {
        private static readonly VisioPSSession Session = new VisioPSSession();

        [MUT.ClassCleanup]
        public static void ClassCleanup()
        {
            try { ShapeOperationCmdletBindingTests.Session.Cmd_Close_VisioApplication(true); }
            catch (System.Exception) { }
            ShapeOperationCmdletBindingTests.Session.CleanUp();
        }

        // -- Copy-VisioShape --

        [MUT.TestMethod]
        public void CopyVisioShape_ShapeParameter_DuplicatesThatShape()
        {
            var results = ShapeOperationCmdletBindingTests.Session.RunInNewDocument<string>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) +
                "$a.Text = 'original'; Select-VisioShape SelectNone; Copy-VisioShape -Shape $a; " +
                "$all = @(Get-VisioShape); \"$($all.Count)|$(@($all | Where-Object { $_.Text -eq 'original' }).Count)\"");
            MUT.Assert.AreEqual("3|2", results.Single());
        }

        [MUT.TestMethod]
        public void CopyVisioShape_WithoutShapeParameter_DuplicatesTheSelection()
        {
            var results = ShapeOperationCmdletBindingTests.Session.RunInNewDocument<int>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) +
                "Select-VisioShape SelectAll; Copy-VisioShape; @(Get-VisioShape).Count");
            MUT.Assert.AreEqual(4, results.Single());
        }

        [MUT.TestMethod]
        public void CopyVisioShape_NothingSelected_DoesNothing()
        {
            var results = ShapeOperationCmdletBindingTests.Session.RunInNewDocument<int>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) +
                "Select-VisioShape SelectNone; Copy-VisioShape; @(Get-VisioShape).Count");
            MUT.Assert.AreEqual(2, results.Single());
        }

        // -- -Shape ignores the current selection (#314). $c is drawn last, so it is selected. --

        [MUT.DataTestMethod]
        [MUT.DataRow("Copy-VisioShape -Shape $a; @(Get-VisioShape).Count -eq 4")]
        [MUT.DataRow("(Join-VisioShape -Shape $a, $b).Shapes.Count -eq 2")]
        [MUT.DataRow("$x = $c.CellsU('PinX').ResultIU; Format-VisioShape -Shape $a -NudgeX 1; $c.CellsU('PinX').ResultIU -eq $x")]
        [MUT.DataRow("Format-VisioShape -Shape $a, $b -AlignHorizontal Left; $a.CellsU('PinX').ResultIU -eq 0.5 -and $b.CellsU('PinX').ResultIU -eq 0.5")]
        public void ShapeParameter_AnotherShapeIsSelected_LeavesThatShapeOut(string script)
        {
            var results = ShapeOperationCmdletBindingTests.Session.RunInNewDocument<bool>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) + CmdletScriptExtensions.Rect("$c", 6, 0) + script);
            MUT.Assert.IsTrue(results.Single());
        }

        [MUT.TestMethod]
        public void ExportVisioShape_AnotherShapeIsSelected_ExportsOnlyTheGivenShape()
        {
            using (var folder = new TempFolder())
            {
                var results = ShapeOperationCmdletBindingTests.Session.RunInNewDocument<bool>(
                    CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$c", 6, 0) + "$a.Text = 'given'; $c.Text = 'selected'; " +
                    "Export-VisioShape '" + folder.File("s.svg") + "' -Shape $a; " +
                    "$svg = Get-Content '" + folder.File("s.svg") + "' -Raw; $svg.Contains('given') -and -not $svg.Contains('selected')");
                MUT.Assert.IsTrue(results.Single());
            }
        }

        // -- Join-VisioShape and Split-VisioShape --

        [MUT.TestMethod]
        public void JoinVisioShape_ShapeParameter_ReturnsAGroupOfThoseShapes()
        {
            var results = ShapeOperationCmdletBindingTests.Session.RunInNewDocument<string>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) + CmdletScriptExtensions.Rect("$c", 6, 0) +
                "Select-VisioShape SelectNone; $g = Join-VisioShape -Shape $a, $b; " +
                "\"$($g.Shapes.Count)|$(@(Get-VisioShape).Count)\"");
            MUT.Assert.AreEqual("2|2", results.Single());
        }

        [MUT.TestMethod]
        public void JoinVisioShape_WithoutShapeParameter_GroupsTheSelection()
        {
            var results = ShapeOperationCmdletBindingTests.Session.RunInNewDocument<int>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) + CmdletScriptExtensions.Rect("$c", 6, 0) +
                "Select-VisioShape SelectAll; (Join-VisioShape).Shapes.Count");
            MUT.Assert.AreEqual(3, results.Single());
        }

        [MUT.TestMethod]
        public void SplitVisioShape_ShapeParameter_UngroupsJustThatGroup()
        {
            var results = ShapeOperationCmdletBindingTests.Session.RunInNewDocument<string>(
                string.Concat(Enumerable.Range(0, 4).Select(i => CmdletScriptExtensions.Rect("$s" + i, i * 3, 0))) +
                "Select-VisioShape SelectNone; $g1 = Join-VisioShape -Shape $s0, $s1; " +
                "Select-VisioShape SelectNone; $g2 = Join-VisioShape -Shape $s2, $s3; $id2 = $g2.ID; " +
                "Split-VisioShape -Shape $g1; $ids = @(Get-VisioShape | ForEach-Object { $_.ID }); " +
                "\"$($ids.Count)|$($ids -contains $id2)\"");
            MUT.Assert.AreEqual("3|True", results.Single());
        }

        [MUT.TestMethod]
        public void SplitVisioShape_WithoutShapeParameter_UngroupsTheSelection()
        {
            var results = ShapeOperationCmdletBindingTests.Session.RunInNewDocument<int>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) +
                "Select-VisioShape SelectAll; $g = Join-VisioShape; " +
                "Select-VisioShape SelectNone; Select-VisioShape $g; Split-VisioShape; @(Get-VisioShape).Count");
            MUT.Assert.AreEqual(2, results.Single());
        }

        // -- Test-VisioShape --

        [MUT.TestMethod]
        public void TestVisioShape_ReportsWhetherAnythingIsSelected()
        {
            var results = ShapeOperationCmdletBindingTests.Session.RunInNewDocument<string>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) +
                "Select-VisioShape SelectNone; $none = Test-VisioShape; Select-VisioShape $a; " +
                "\"$none|$(Test-VisioShape)\"");
            MUT.Assert.AreEqual("False|True", results.Single());
        }

        // -- Measure-VisioShape --

        [MUT.TestMethod]
        public void MeasureVisioShape_ShapeArray_ReturnsOneRecordPerShapeInOrder()
        {
            var results = ShapeOperationCmdletBindingTests.Session.RunInNewDocument<string>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) +
                "$m = @(Measure-VisioShape -Shape $b, $a); " +
                "\"$($m.Count)|$($m[0].ShapeID -eq $b.ID)|$($m[1].ShapeID -eq $a.ID)|$($m[0].XFormWidth)x$($m[0].XFormHeight)|$($m[0].XFormPinX)\"");
            MUT.Assert.AreEqual("2|True|True|1x1|3.5", results.Single());
        }

        [MUT.TestMethod]
        public void MeasureVisioShape_NothingSelected_ReturnsNothing()
        {
            var results = ShapeOperationCmdletBindingTests.Session.RunInNewDocument<int>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) +
                "Select-VisioShape SelectNone; @(Measure-VisioShape).Count");
            MUT.Assert.AreEqual(0, results.Single());
        }

        // -- Set-VisioText --

        [MUT.TestMethod]
        public void SetVisioText_FewerTextsThanShapes_ReusesTheTexts()
        {
            var results = ShapeOperationCmdletBindingTests.Session.RunInNewDocument<string>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) + CmdletScriptExtensions.Rect("$c", 6, 0) +
                "Set-VisioText 'x', 'y' -Shape $a, $b, $c; $a.Text + $b.Text + $c.Text");
            MUT.Assert.AreEqual("xyx", results.Single());
        }

        [MUT.TestMethod]
        public void SetVisioText_WithoutShapeParameter_UsesTheSelection()
        {
            var results = ShapeOperationCmdletBindingTests.Session.RunInNewDocument<string>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) +
                "Select-VisioShape SelectNone; Select-VisioShape $b; Set-VisioText -Text 'hello'; " +
                "\"$($a.Text)|$($b.Text)\"");
            MUT.Assert.AreEqual("|hello", results.Single());
        }

        [MUT.TestMethod]
        public void SetVisioText_IsUndoneInOneStep()
        {
            var results = ShapeOperationCmdletBindingTests.Session.RunInNewDocument<string>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) +
                "Set-VisioText 'one' -Shape $a, $b; Undo-VisioApplication; \"$($a.Text)|$($b.Text)\"");
            MUT.Assert.AreEqual("|", results.Single());
        }

        [MUT.TestMethod]
        public void SetVisioText_WithoutText_ReportsTheMissingMandatoryParameter()
        {
            var ex = ShapeOperationCmdletBindingTests.Session.ExpectFailureInNewDocument("Set-VisioText");
            MUT.StringAssert.Contains(CmdletScriptExtensions.MessageOf(ex), "Text");
        }

        // -- New-VisioContainer --

        [MUT.TestMethod]
        public void NewVisioContainer_Master_WrapsTheSelectedShapes()
        {
            var results = ShapeOperationCmdletBindingTests.Session.RunInNewDocument<string>(
                CmdletScriptExtensions.Rect("$a", 0, 0) + CmdletScriptExtensions.Rect("$b", 3, 0) + CmdletScriptExtensions.Rect("$c", 6, 0) +
                "$m = Get-VisioMaster 'Plain' -Document (Open-VisioDocument 'SDCONT_U.VSSX'); " +
                "Select-VisioShape SelectNone; Select-VisioShape $a, $b; $k = New-VisioContainer -Master $m; " +
                "$members = @($k.ContainerProperties.GetMemberShapes(0)); " +
                "\"$($members.Count)|$($members -contains $a.ID)|$($members -contains $b.ID)\"");
            MUT.Assert.AreEqual("2|True|True", results.Single());
        }

        [MUT.TestMethod]
        public void NewVisioContainer_NullMaster_FailsValidation()
        {
            var ex = ShapeOperationCmdletBindingTests.Session.ExpectFailureInNewDocument("New-VisioContainer -Master $null");
            MUT.StringAssert.Contains(CmdletScriptExtensions.MessageOf(ex), "Master");
        }

        [MUT.TestMethod]
        public void NewVisioContainer_WithoutMaster_ReportsTheMissingMandatoryParameter()
        {
            var ex = ShapeOperationCmdletBindingTests.Session.ExpectFailureInNewDocument("New-VisioContainer");
            MUT.StringAssert.Contains(CmdletScriptExtensions.MessageOf(ex), "Master");
        }
    }
}
