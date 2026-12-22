using System.Collections.Generic;
using System.Linq;
using GRAPH = VisioAutomation.Models.Layouts.DirectedGraph;
using GRID = VisioAutomation.Models.Layouts.Grid;
using MUT = Microsoft.VisualStudio.TestTools.UnitTesting;

namespace VTest.Models
{
    // Argument checks and verbose messages that every client.Model draw method should have (#223).
    [MUT.TestClass]
    public class ModelCommandsArgumentAndLoggingTests : Framework.VTest
    {
        private class RecordingContext : VisioScripting.ClientContext
        {
            public readonly List<string> Verbose = new List<string>();

            public override void WriteDebug(string s) { }
            public override void WriteUser(string s) { }
            public override void WriteError(string s) { }
            public override void WriteVerbose(string s) { this.Verbose.Add(s); }
            public override void WriteWarning(string s) { }
        }

        [MUT.TestMethod]
        public void DrawMethods_NullModel_ThrowArgumentNullException()
        {
            var model = this.GetScriptingClient().Model;
            var target = VisioScripting.TargetPage.Auto;

            assert_null_argument("layout", () => model.DrawGridIntoPage(target, null));
            assert_null_argument("dt_model", () => model.DrawDataTableModelIntoPage(target, null));
            assert_null_argument("xmlmodel", () => model.DrawXmlModelIntoPage(target, null));
            assert_null_argument("chartdocument", () => model.DrawOrgChartDocument(null));
            assert_null_argument("dgdoc", () => model.DrawDirectedGraphDocument(null, null));
        }

        [MUT.TestMethod]
        public void DrawMethods_ModelWithoutItsData_ThrowArgumentNullException()
        {
            var model = this.GetScriptingClient().Model;
            var target = VisioScripting.TargetPage.Auto;

            assert_null_argument("dt_model", () => model.DrawDataTableModelIntoPage(target, new VisioAutomation.Models.Data.DataTableModel()));
            assert_null_argument("xmlmodel", () => model.DrawXmlModelIntoPage(target, new VisioAutomation.Models.Data.XmlModel()));
        }

        [MUT.TestMethod]
        public void DrawDirectedGraphDocument_NullLayout_ThrowsWithoutCreatingADocument()
        {
            var client = this.GetScriptingClient();
            var documents = this.GetVisioApplication().Documents;
            int count_before = documents.Count;

            var dgdoc = new GRAPH.DirectedGraphDocument();
            dgdoc.Layouts.Add(null);

            MUT.Assert.ThrowsExactly<System.ArgumentException>(() => client.Model.DrawDirectedGraphDocument(dgdoc, null));
            MUT.Assert.AreEqual(count_before, documents.Count, "no document should have been created");
        }

        [MUT.TestMethod]
        public void PageDrawMethods_WriteStartAndFinishVerboseMessages()
        {
            var context = new RecordingContext();
            var client = new VisioScripting.Client(this.GetVisioApplication(), context);
            client.Document.NewDocument();

            var stencil = client.Document.OpenStencilDocument("basic_u.vss");
            var grid = new GRID.GridLayout(2, 1, new VisioAutomation.Core.Size(1, 1), stencil.Masters.ItemU["Rectangle"]);
            assert_logged(context, "grid", () => client.Model.DrawGridIntoPage(VisioScripting.TargetPage.Auto, grid));

            var table = new VisioAutomation.Models.Data.DataTableModel { DataTable = new System.Data.DataTable() };
            table.DataTable.Columns.Add("A");
            table.DataTable.Rows.Add("1");
            assert_logged(context, "data table", () => client.Model.DrawDataTableModelIntoPage(VisioScripting.TargetPage.Auto, table));

            var xml = new VisioAutomation.Models.Data.XmlModel { XmlDocument = new System.Xml.XmlDocument() };
            xml.XmlDocument.LoadXml("<root><child/></root>");
            assert_logged(context, "XML model", () => client.Model.DrawXmlModelIntoPage(VisioScripting.TargetPage.Auto, xml));

            client.Document.CloseDocument(VisioScripting.TargetDocuments.Auto);
        }

        private static void assert_null_argument(string expected_name, System.Action action)
        {
            var ex = MUT.Assert.ThrowsExactly<System.ArgumentNullException>(action);
            MUT.Assert.AreEqual(expected_name, ex.ParamName);
        }

        private static void assert_logged(RecordingContext context, string subject, System.Action draw)
        {
            context.Verbose.Clear();
            draw();
            MUT.Assert.IsTrue(context.Verbose.Any(s => s.StartsWith("Start drawing " + subject)), "missing the start message for " + subject);
            MUT.Assert.IsTrue(context.Verbose.Contains("Finished drawing " + subject), "missing the finish message for " + subject);
        }
    }
}
