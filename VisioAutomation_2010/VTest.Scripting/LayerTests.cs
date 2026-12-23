using System.Linq;
using MUT = Microsoft.VisualStudio.TestTools.UnitTesting;
using VA = VisioAutomation;

namespace VTest.Scripting
{
    [MUT.TestClass]
    public class LayerTests : Framework.VTest
    {
        [MUT.TestMethod]
        public void GetLayersOnPage_ReturnsTheLayersOfThePage()
        {
            var client = this.GetScriptingClient();
            var doc = client.Document.NewDocument();
            var page = doc.Pages[1];

            MUT.Assert.AreEqual(0, client.Layer.GetLayersOnPage(VisioScripting.TargetPage.Auto).Count);

            page.Layers.Add("walls");
            page.Layers.Add("doors");
            var names = client.Layer.GetLayersOnPage(new VisioScripting.TargetPage(page)).Select(l => l.NameU).ToList();
            MUT.CollectionAssert.AreEquivalent(new[] { "walls", "doors" }, names);

            client.Document.CloseDocument(VisioScripting.TargetDocuments.Auto);
        }

        [MUT.TestMethod]
        public void FindLayersOnPageByName_ReturnsTheMatchingLayer()
        {
            var client = this.GetScriptingClient();
            var doc = client.Document.NewDocument();
            var page = doc.Pages[1];
            page.Layers.Add("walls");
            page.Layers.Add("doors");

            var layer = client.Layer.FindLayersOnPageByName(VisioScripting.TargetPage.Auto, "doors");
            MUT.Assert.AreEqual("doors", layer.NameU);

            client.Document.CloseDocument(VisioScripting.TargetDocuments.Auto);
        }

        [MUT.TestMethod]
        public void FindLayersOnPageByName_BadNames_Throw()
        {
            var client = this.GetScriptingClient();
            client.Document.NewDocument();

            MUT.Assert.ThrowsExactly<VA.Exceptions.VisioOperationException>(
                () => client.Layer.FindLayersOnPageByName(VisioScripting.TargetPage.Auto, "missing"));
            MUT.Assert.ThrowsExactly<System.ArgumentException>(
                () => client.Layer.FindLayersOnPageByName(VisioScripting.TargetPage.Auto, ""));
            MUT.Assert.ThrowsExactly<System.ArgumentNullException>(
                () => client.Layer.FindLayersOnPageByName(VisioScripting.TargetPage.Auto, null));

            client.Document.CloseDocument(VisioScripting.TargetDocuments.Auto);
        }
    }
}
