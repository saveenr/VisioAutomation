using MUT = Microsoft.VisualStudio.TestTools.UnitTesting;
using VA = VisioAutomation;

namespace VTest.Scripting
{
    [MUT.TestClass]
    public class LockTests : Framework.VTest
    {
        [MUT.TestMethod]
        public void SetLockCells_OnOneShape_ChangesOnlyTheGivenLocksOfThatShape()
        {
            var client = this.GetScriptingClient();
            client.Document.NewDocument();
            var s1 = client.Draw.DrawRectangle(VisioScripting.TargetPage.Auto, 0, 0, 1, 1);
            var s2 = client.Draw.DrawRectangle(VisioScripting.TargetPage.Auto, 2, 0, 3, 1);

            var lockcells = new VA.Shapes.LockCells();
            lockcells.MoveX = "1";
            lockcells.Delete = "1";
            client.Lock.SetLockCells(new VisioScripting.TargetShapes(s1), lockcells);

            var actual = client.Lock.GetLockCells(new VisioScripting.TargetShapes(s1, s2), VA.Core.CellValueType.Result);
            MUT.Assert.AreEqual(2, actual.Count);
            MUT.Assert.AreEqual("1", actual[s1.ID].MoveX.Value);
            MUT.Assert.AreEqual("1", actual[s1.ID].Delete.Value);
            MUT.Assert.AreEqual("0", actual[s1.ID].MoveY.Value);
            MUT.Assert.AreEqual("0", actual[s2.ID].MoveX.Value);

            client.Document.CloseDocument(VisioScripting.TargetDocuments.Auto);
        }

        [MUT.TestMethod]
        public void SetAndGetLockCells_AutoTarget_UseTheSelection()
        {
            var client = this.GetScriptingClient();
            client.Document.NewDocument();
            var s1 = client.Draw.DrawRectangle(VisioScripting.TargetPage.Auto, 0, 0, 1, 1);
            var s2 = client.Draw.DrawRectangle(VisioScripting.TargetPage.Auto, 2, 0, 3, 1);

            client.Selection.SelectNone(VisioScripting.TargetWindow.Auto);
            client.Selection.SelectShapesById(VisioScripting.TargetWindow.Auto, s2);
            var lockcells = new VA.Shapes.LockCells();
            lockcells.Rotate = "1";
            client.Lock.SetLockCells(VisioScripting.TargetShapes.Auto, lockcells);

            var selected = client.Lock.GetLockCells(VisioScripting.TargetShapes.Auto, VA.Core.CellValueType.Result);
            MUT.Assert.AreEqual(1, selected.Count);
            MUT.Assert.AreEqual("1", selected[s2.ID].Rotate.Value);

            var other = client.Lock.GetLockCells(new VisioScripting.TargetShapes(s1), VA.Core.CellValueType.Result);
            MUT.Assert.AreEqual("0", other[s1.ID].Rotate.Value);

            client.Document.CloseDocument(VisioScripting.TargetDocuments.Auto);
        }

        [MUT.TestMethod]
        public void GetLockCells_NothingSelected_ReturnsAnEmptyDictionary()
        {
            var client = this.GetScriptingClient();
            client.Document.NewDocument();

            var actual = client.Lock.GetLockCells(VisioScripting.TargetShapes.Auto, VA.Core.CellValueType.Result);
            MUT.Assert.AreEqual(0, actual.Count);

            client.Document.CloseDocument(VisioScripting.TargetDocuments.Auto);
        }
    }
}
