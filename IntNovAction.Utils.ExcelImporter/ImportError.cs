namespace IntNovAction.Utils.ExcelImporter
{
    /// <summary>
    /// Summary of an import
    /// </summary>
    public enum ImportErrorResult
    {
        /// <summary>No errors</summary>
        Ok,

        /// <summary>There are errors and no item was imported</summary>
        Error,

        /// <summary>There are errors, but some items were imported</summary>
        PartialOk
    }
}