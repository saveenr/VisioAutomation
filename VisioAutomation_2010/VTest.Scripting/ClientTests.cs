using MUT=Microsoft.VisualStudio.TestTools.UnitTesting;

namespace VTest.Scripting
{
    [MUT.TestClass]
    public class ClientTests : Framework.VTest
    {
        // A client with no application attached: commands say so instead of failing with a null reference (#318)
        [MUT.TestMethod]
        public void NoApplication_CommandsThatNeedOne_ThrowArgumentException()
        {
            var client = new VisioScripting.Client(null);

            var ex = MUT.Assert.ThrowsExactly<System.ArgumentException>(() => client.Undo.UndoLastAction());
            MUT.StringAssert.Contains(ex.Message, "No Visio Application available");
            MUT.Assert.ThrowsExactly<System.ArgumentException>(() => client.Undo.RedoLastAction());
            MUT.Assert.ThrowsExactly<System.ArgumentException>(() => client.Document.NewDocument());
            MUT.Assert.ThrowsExactly<System.ArgumentException>(() => client.Application.GetWindowRectangle());
        }

        [MUT.TestMethod]
        public void NoApplication_CommandsThatDoNotNeedOne_DoNotThrow()
        {
            var client = new VisioScripting.Client(null);

            MUT.Assert.IsFalse(client.Document.HasActiveDocument);
            client.Application.CloseApplication();
            client.Application.MoveWindowToFront();
        }

        [MUT.TestMethod]
        public void Document_CloseAllDocumentsWithoutSaving_NewDocStartsWithNoSelection()
        {
            var client = this.GetScriptingClient();
            client.Document.CloseAllDocumentsWithoutSaving();

            MUT.Assert.IsFalse(client.Document.HasActiveDocument);

            var doc1 = client.Document.NewDocument();
            MUT.Assert.IsTrue(client.Document.HasActiveDocument);
            MUT.Assert.IsFalse(client.Selection.ContainsShapes(VisioScripting.TargetSelection.Auto));

            client.Draw.DrawRectangle(VisioScripting.TargetPage.Auto, 0, 0, 1, 1);
            MUT.Assert.IsTrue(client.Document.HasActiveDocument);
            MUT.Assert.IsTrue(client.Selection.ContainsShapes(VisioScripting.TargetSelection.Auto));
            MUT.Assert.IsTrue(client.Selection.ContainsShapes(VisioScripting.TargetSelection.Auto, 1));
            MUT.Assert.IsFalse(client.Selection.ContainsShapes(VisioScripting.TargetSelection.Auto, 2));

            client.Draw.DrawRectangle(VisioScripting.TargetPage.Auto, 2, 2, 3, 3);
            client.Selection.SelectAllShapes(VisioScripting.TargetWindow.Auto);
            MUT.Assert.IsTrue(client.Document.HasActiveDocument);
            MUT.Assert.IsTrue(client.Selection.ContainsShapes(VisioScripting.TargetSelection.Auto));
            MUT.Assert.IsTrue(client.Selection.ContainsShapes(VisioScripting.TargetSelection.Auto, 1));
            MUT.Assert.IsTrue(client.Selection.ContainsShapes(VisioScripting.TargetSelection.Auto, 2));

            client.Selection.SelectNone(VisioScripting.TargetWindow.Auto);
            MUT.Assert.IsTrue(client.Document.HasActiveDocument);
            MUT.Assert.IsFalse(client.Selection.ContainsShapes(VisioScripting.TargetSelection.Auto));

            client.Document.CloseDocument(VisioScripting.TargetDocuments.Auto);
        }
    }
}