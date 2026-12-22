namespace VisioAutomation.Models.Data
{
    public class DataTableModel
    {
        public DataTableModel()
        {
            // The cell size used before CellWidth and CellHeight were honored.
            this.CellWidth = 1.0;
            this.CellHeight = 1.0;
        }

        public System.Data.DataTable DataTable { get; set; }
        /// <summary>Width in inches of every column that ColumnWidths does not size.</summary>
        public double CellWidth { get; set; }
        /// <summary>Height in inches of every row that RowHeights does not size.</summary>
        public double CellHeight { get; set; }
        /// <summary>
        /// Optional widths in inches, one per column from the left. Columns beyond the end of the array use CellWidth,
        /// and extra entries are ignored. Null (the default) means every column uses CellWidth.
        /// </summary>
        /// <remarks>An array, not an IList, because Windows PowerShell cannot assign an array to an IList property.</remarks>
        public double[] ColumnWidths { get; set; }
        /// <summary>
        /// Optional heights in inches, one per row from the top. Rows beyond the end of the array use CellHeight,
        /// and extra entries are ignored. Null (the default) means every row uses CellHeight.
        /// </summary>
        public double[] RowHeights { get; set; }
        public double CellSpacing { get; set; }
    }
}