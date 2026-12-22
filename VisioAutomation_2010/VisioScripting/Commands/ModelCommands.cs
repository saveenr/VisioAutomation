using System.Collections.Generic;
using System.Linq;
using IVisio = Microsoft.Office.Interop.Visio;
using ORG = VisioAutomation.Models.Documents.OrgCharts;
using GRAPH = VisioAutomation.Models.Layouts.DirectedGraph;
using GRID = VisioAutomation.Models.Layouts.Grid;
using SXL = System.Xml.Linq;

namespace VisioScripting.Commands
{
    public class ModelCommands : CommandSet
    {
        internal ModelCommands(Client client) :
            base(client)
        {

        }

        internal List<IVisio.Shape> _draw_data_table(VisioScripting.TargetPage targetpage,
            System.Data.DataTable datatable,
            IList<double> widths,
            IList<double> heights,
            VisioAutomation.Core.Size cellspacing)
        {
            if (datatable == null)
            {
                throw new System.ArgumentNullException(nameof(datatable));
            }

            if (widths == null)
            {
                throw new System.ArgumentNullException(nameof(widths));
            }

            if (heights == null)
            {
                throw new System.ArgumentNullException(nameof(heights));
            }

            if (datatable.Rows.Count < 1)
            {
                throw new System.ArgumentOutOfRangeException(nameof(datatable),"DataTable must have at least one row");
            }

            targetpage = targetpage.ResolveToPage(this._client);
            string master = "Rectangle";
            string stencil = "basic_u.vss";
            var stencildoc = this._client.Document.OpenStencilDocument(stencil);
            var stencildoc_masters = stencildoc.Masters;
            var masterobj = stencildoc_masters.ItemU[master];
            
            targetpage.Page.Background = 0; // ensure this is a foreground page

            var pagesize = VisioAutomation.Pages.PageHelper.GetSize(targetpage.Page);

            var layout = new GRID.GridLayout(datatable.Columns.Count, datatable.Rows.Count, new VisioAutomation.Core.Size(1, 1), masterobj);
            layout.Origin = new VisioAutomation.Core.Point(0, pagesize.Height);
            layout.CellSpacing = cellspacing;
            layout.RowDirection = GRID.RowDirection.TopToBottom;

            // Honor the requested column widths and row heights. A column or row beyond
            // the end of its list keeps the default size of 1 inch.
            foreach (var i in Enumerable.Range(0, System.Math.Min(widths.Count, layout.Columns.Count)))
            {
                layout.Columns[i].Width = widths[i];
            }

            foreach (var i in Enumerable.Range(0, System.Math.Min(heights.Count, layout.Rows.Count)))
            {
                layout.Rows[i].Height = heights[i];
            }

            layout.PerformLayout();

            foreach (var i in Enumerable.Range(0, datatable.Rows.Count))
            {
                var row = datatable.Rows[i];

                for (int col_index = 0; col_index < row.ItemArray.Length; col_index++)
                {
                    var col = row.ItemArray[col_index];
                    var cur_label = (col != null) ? col.ToString() : string.Empty;
                    var node = layout.GetNode(col_index, i);
                    node.Text = cur_label;
                }
            }

            using (var undoscope = this._client.Undo.NewUndoScope(nameof(DrawDataTableModelIntoPage)))
            {
                layout.Render(targetpage.Page);
                targetpage.Page.ResizeToFitContents();
            }

            var shapes = layout.Nodes.Select(n => n.Shape).ToList();
            return shapes;
        }

        public void DrawGridIntoPage(VisioScripting.TargetPage targetpage, GRID.GridLayout layout)
        {
            if (layout == null)
            {
                throw new System.ArgumentNullException(nameof(layout));
            }

            targetpage = targetpage.ResolveToPage(this._client);
            this._client.Output.WriteVerbose("Start drawing grid: {0} columns, {1} rows", layout.ColumnCount, layout.RowCount);
            this._client.Output.WriteVerbose("Drawing on page: \"{0}\"", targetpage.Page.Name);
            layout.PerformLayout();

            using (var undoscope = this._client.Undo.NewUndoScope(nameof(DrawGridIntoPage)))
            {
                layout.Render(targetpage.Page);
            }

            this._client.Output.WriteVerbose("Finished drawing grid");
        }

        public void DrawDataTableModelIntoPage(VisioScripting.TargetPage targetpage, VisioAutomation.Models.Data.DataTableModel dt_model)
        {
            if (dt_model == null)
            {
                throw new System.ArgumentNullException(nameof(dt_model));
            }

            if (dt_model.DataTable == null)
            {
                throw new System.ArgumentNullException(nameof(dt_model), "The model's DataTable must not be null");
            }

            int num_columns = dt_model.DataTable.Columns.Count;
            int num_rows = dt_model.DataTable.Rows.Count;
            var widths = _get_cell_sizes(dt_model.ColumnWidths, nameof(dt_model.ColumnWidths), dt_model.CellWidth, nameof(dt_model.CellWidth), num_columns);
            var heights = _get_cell_sizes(dt_model.RowHeights, nameof(dt_model.RowHeights), dt_model.CellHeight, nameof(dt_model.CellHeight), num_rows);

            targetpage = targetpage.ResolveToPage(this._client);
            this._client.Output.WriteVerbose("Start drawing data table: {0} columns, {1} rows", num_columns, num_rows);
            this._client.Output.WriteVerbose("Drawing on page: \"{0}\"", targetpage.Page.Name);

            var spacing = new VisioAutomation.Core.Size(dt_model.CellSpacing, dt_model.CellSpacing);
            this._draw_data_table(targetpage, dt_model.DataTable, widths, heights, spacing);

            this._client.Output.WriteVerbose("Finished drawing data table");
        }

        // One size per column or row: the explicit size if there is one, otherwise the default.
        private static List<double> _get_cell_sizes(double[] sizes, string sizes_name, double default_size, string default_name, int count)
        {
            var result = new List<double>(count);
            for (int i = 0; i < count; i++)
            {
                bool is_explicit = sizes != null && i < sizes.Length;
                double size = is_explicit ? sizes[i] : default_size;
                if (!(size > 0.0))
                {
                    string name = is_explicit ? string.Format("{0}[{1}]", sizes_name, i) : default_name;
                    throw new System.ArgumentOutOfRangeException(name, size, "The size must be greater than zero");
                }

                result.Add(size);
            }

            return result;
        }

        public void DrawXmlModelIntoPage(VisioScripting.TargetPage targetpage, VisioAutomation.Models.Data.XmlModel xmlmodel)
        {
            if (xmlmodel == null)
            {
                throw new System.ArgumentNullException(nameof(xmlmodel));
            }

            if (xmlmodel.XmlDocument == null)
            {
                throw new System.ArgumentNullException(nameof(xmlmodel), "The model's XmlDocument must not be null");
            }

            targetpage = targetpage.ResolveToPage(this._client);
            this._client.Output.WriteVerbose("Start drawing XML model");
            this._client.Output.WriteVerbose("Drawing on page: \"{0}\"", targetpage.Page.Name);

            var tree_drawing = new VisioAutomation.Models.Layouts.Tree.Drawing();
            this._build_from_xml_doc(xmlmodel.XmlDocument, tree_drawing);

            using (var undoscope = this._client.Undo.NewUndoScope(nameof(DrawXmlModelIntoPage)))
            {
                tree_drawing.Render(targetpage.Page);
            }

            this._client.Output.WriteVerbose("Finished drawing XML model");
        }

        private void _build_from_xml_doc(System.Xml.XmlDocument xml_document, VisioAutomation.Models.Layouts.Tree.Drawing tree_drawing)
        {
            var document_element = xml_document.DocumentElement;
            if (document_element == null)
            {
                throw new System.ArgumentException("The XML document has no document element", nameof(xml_document));
            }

            var n = new VisioAutomation.Models.Layouts.Tree.Node();
            tree_drawing.Root = n;
            n.Text = new VisioAutomation.Models.Text.Element(document_element.Name);
            this._build_from_xml_element(document_element, n);

        }

        private void _build_from_xml_element(System.Xml.XmlElement x, VisioAutomation.Models.Layouts.Tree.Node parent)
        {
            foreach (System.Xml.XmlNode xchild in x.ChildNodes)
            {
                if (xchild is System.Xml.XmlElement)
                {
                    var nchild = new VisioAutomation.Models.Layouts.Tree.Node();
                    nchild.Text = new VisioAutomation.Models.Text.Element(xchild.Name);

                    parent.Children.Add(nchild);
                    this._build_from_xml_element((System.Xml.XmlElement)xchild, nchild);
                }
            }
        }

        public void DrawOrgChartDocument(ORG.OrgChartDocument chartdocument)
        {
            if (chartdocument == null)
            {
                throw new System.ArgumentNullException(nameof(chartdocument));
            }

            var cmdtarget = this._client.GetCommandTarget(CommandTargetFlags.RequireApplication);

            this._client.Output.WriteVerbose("Start OrgChart Rendering");

            // The chart is rendered into a new document, and each of its pages is sized by the render itself.
            var application = cmdtarget.Application;
            chartdocument.Render(application);

            this._client.Output.WriteVerbose("Finished OrgChart Rendering");
        }

        public void DrawDirectedGraphDocument(GRAPH.DirectedGraphDocument dgdoc, GRAPH.DirectedGraphStyling dgstyling)
        {
            if (dgdoc == null)
            {
                throw new System.ArgumentNullException(nameof(dgdoc));
            }

            // Checked before the new document is created, so a bad model does not leave a stray document open.
            if (dgdoc.Layouts.Contains(null))
            {
                throw new System.ArgumentException("The directed graph document has a layout set to null", nameof(dgdoc));
            }

            var cmdtarget = this._client.GetCommandTarget(CommandTargetFlags.RequireApplication);

            this._client.Output.WriteVerbose("Start rendering directed graph");
            var app = cmdtarget.Application;

            this._client.Output.WriteVerbose("Creating a New Document For the Directed Graphs");
            this._client.Output.WriteVerbose("Number of Layouts: {0}", dgdoc.Layouts.Count);
            this._client.Output.WriteVerbose("Template: {0}", dgdoc.Template);
            var doc = this._client.Document.NewDocumentFromTemplate(dgdoc.Template);

            int num_pages_created = 0;
            var doc_pages = doc.Pages;

            foreach (int i in Enumerable.Range(0, dgdoc.Layouts.Count))
            {
                var dg_layout = dgdoc.Layouts[i];
                                
                // if this is the first page to draw
                // then reuse the initial empty page in the document
                // otherwise, create a new page.
                var page = num_pages_created == 0 ? app.ActivePage : doc_pages.Add();

                this._client.Output.WriteVerbose("Rendering on page: \"{0}\",{1}", page.Name, i + 1);

                var renderer = new GRAPH.MsaglRenderer();
                renderer.LayoutOptions = dg_layout.LayoutOptions;
                // styling carried by the document wins over the styling passed in, which acts as the fallback
                var styling = dgdoc.Styling ?? dgstyling;
                if (styling != null)
                {
                    renderer.Styling = styling;
                }
                renderer.Render(page, dg_layout);

                // A page border set on this layout wins, and the renderer has already applied it.
                // Otherwise the document's border size applies.
                if (!dg_layout.LayoutOptions.IsPageBorderWidthSet)
                {
                    var targetpages = new VisioScripting.TargetPages(page);
                    this._client.Page.ResizePageToFitContents(targetpages, dgdoc.BorderSize);
                }
                this._client.View.SetZoomToObject(VisioScripting.TargetWindow.Auto, VisioScripting.Models.ZoomToObject.Page);
                this._client.Output.WriteVerbose("Finished rendering page");

                num_pages_created++;
            }

            this._client.Output.WriteVerbose("Finished rendering all pages");
            this._client.Output.WriteVerbose("Finished rendering directed graph.");
        }

        [System.Obsolete("Renamed to DrawGridIntoPage. This name will be removed in a later release.")]
        public void DrawGrid(VisioScripting.TargetPage targetpage, GRID.GridLayout layout)
        {
            this.DrawGridIntoPage(targetpage, layout);
        }

        [System.Obsolete("Renamed to DrawDataTableModelIntoPage. This name will be removed in a later release.")]
        public void DrawDataTableModel(VisioScripting.TargetPage targetpage, VisioAutomation.Models.Data.DataTableModel dt_model)
        {
            this.DrawDataTableModelIntoPage(targetpage, dt_model);
        }

        [System.Obsolete("Renamed to DrawOrgChartDocument, which no longer takes a TargetPage (the application comes from the client). This name will be removed in a later release.")]
        public void DrawOrgChart(VisioScripting.TargetPage targetpage, ORG.OrgChartDocument chartdocument)
        {
            this.DrawOrgChartDocument(chartdocument);
        }

        [System.Obsolete("Renamed to DrawXmlModelIntoPage. This name will be removed in a later release.")]
        public void DrawXmlModel(VisioScripting.TargetPage targetpage, VisioAutomation.Models.Data.XmlModel xmlmodel)
        {
            this.DrawXmlModelIntoPage(targetpage, xmlmodel);
        }

        public GRAPH.DirectedGraphDocument LoadDirectedGraphFromXml(SXL.XDocument xmldoc)
        {
            return Loaders.DirectedGraphDocumentLoader.LoadFromXml(this._client, xmldoc);
        }

        public ORG.OrgChartDocument LoadOrgChartFromXml(SXL.XDocument xmldoc)
        {
            return Loaders.OrgChartDocumentLoader.LoadFromXml(this._client, xmldoc);
        }
    }
}