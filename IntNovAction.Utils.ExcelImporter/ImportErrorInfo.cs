namespace IntNovAction.Utils.ExcelImporter
{
    /// <summary>
    /// An error found during the import
    /// </summary>
    public class ImportErrorInfo
    {
        /// <summary>1-based Excel row of the cell (0 for <see cref="ImportErrorType.ColumnNotFound"/>)</summary>
        public int Row { get; set; }

        /// <summary>1-based Excel column of the cell (0 for <see cref="ImportErrorType.ColumnNotFound"/>)</summary>
        public int Column { get; set; }

        /// <summary>The kind of error</summary>
        public ImportErrorType ErrorType { get; set; }

        /// <summary>
        /// The column letter ("A", "B"...) of the cell, or the mapped header text for <see cref="ImportErrorType.ColumnNotFound"/>
        /// </summary>
        public string ColumnName { get; internal set; }

        /// <summary>The text of the cell with the error (the header text for <see cref="ImportErrorType.DuplicatedColumn"/>)</summary>
        public string CellValue { get; internal set; }
    }

    /// <summary>
    /// Kinds of import errors
    /// </summary>
    public enum ImportErrorType
    {
        /// <summary>The sheet has no data</summary>
        SheetEmpty = 1,

        /// <summary>A column mapped with <c>For</c> is not in the header</summary>
        ColumnNotFound = 2,

        /// <summary>The cell value cannot be converted to the property type</summary>
        InvalidValue = 3,

        /// <summary>The header has several columns with the same text</summary>
        DuplicatedColumn = 4
    }
}