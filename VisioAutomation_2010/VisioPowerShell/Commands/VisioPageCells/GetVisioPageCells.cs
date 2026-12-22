using System.Collections.Generic;
using System.Linq;
using VisioPowerShell.Models;
using SMA = System.Management.Automation;
using IVisio = Microsoft.Office.Interop.Visio;

namespace VisioPowerShell.Commands.VisioPageCells
{
    [SMA.Cmdlet(SMA.VerbsCommon.Get, Nouns.VisioPageCells)]
    public class GetVisioPageCells: VisioCmdlet
    {

        [SMA.Parameter(Mandatory = false)]
        public string[] Cell { get; set; }


        [SMA.Parameter(Mandatory = false)]
        public SMA.SwitchParameter Results { get; set; }

        [SMA.Parameter(Mandatory = false)]
        public Models.ResultType ResultType = ResultType.String;

        // CONTEXT:PAGES
        [SMA.Parameter(Position = 0, Mandatory = false)]
        public IVisio.Page[] Page { get; set; }

        protected override void ProcessRecord()
        {
            var valuetype = this.Results
                ? VisioAutomation.Core.CellValueType.Result
                : VisioAutomation.Core.CellValueType.Formula;

            var targetpages = new VisioScripting.TargetPages(this.Page).ResolveToPages(this.Client);

            if (targetpages.Pages.Count < 1)
            {
                return;
            }

            var template = new VisioPowerShell.Models.PageCells();
            var dicof_name_to_cell = VisioPowerShell.Internal.NamedSrcDictionary.FromCells(template);
            var desired_cells = this.Cell ?? dicof_name_to_cell.Keys.ToArray();
            var query = _create_query(dicof_name_to_cell, desired_cells);
            
            var datatable = new System.Data.DataTable();

            foreach (var page in targetpages.Pages)
            {
                var shapesheet = page.PageSheet;
                var shapeids = new List<int> { shapesheet.ID };
                var temp_datatable = VisioPowerShell.Internal.DataTableHelpers.QueryToDataTable(query, valuetype, this.ResultType, shapeids, page);
                datatable.Merge(temp_datatable);
            }

            // Annotate the returned datatable to disambiguate rows
            var pageid_col = datatable.Columns.Add("PageID", typeof(int));
            int pageid_colindex = 0;
            pageid_col.SetOrdinal(pageid_colindex);
            foreach (int row_index in Enumerable.Range(0,targetpages.Pages.Count))
            {
                var page = targetpages.Pages[row_index];
                datatable.Rows[row_index][pageid_colindex] = page.ID;
            }

            this.WriteObject(datatable);
        }

        private VisioAutomation.ShapeSheet.Query.CellQuery _create_query(
            VisioPowerShell.Internal.NamedSrcDictionary celldic,
            IList<string> cellnames)
        {
            // Names can have wildcards. A name or pattern that matches no cell is an error.
            var resolved_cellnames = celldic.ExpandNames(cellnames, out var invalid_names);

            if (invalid_names.Count > 0)
            {
                var quoted_names = invalid_names.Select( s=> string.Format("\"{0}\"",s));
                string msg = "Invalid cell names: " + string.Join(",", quoted_names);
                this.ThrowError(new System.ArgumentException(msg),
                    "VisioAutomation.GetVisioPageCells.InvalidCellNames",
                    SMA.ErrorCategory.InvalidArgument,
                    cellnames);
            }

            var query = new VisioAutomation.ShapeSheet.Query.CellQuery();

            foreach (string cellname in resolved_cellnames)
            {
                query.Columns.Add(celldic[cellname], cellname);
            }

            return query;
        }
    }
}