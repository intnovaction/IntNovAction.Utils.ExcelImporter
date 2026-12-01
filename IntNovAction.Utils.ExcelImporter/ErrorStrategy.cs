namespace IntNovAction.Utils.ExcelImporter
{
    /// <summary>
    /// What to do with a row that has a cell with an invalid value
    /// </summary>
    public enum ErrorStrategy
    {
        /// <summary>
        /// When an error is found in a column, the corresponding object is not included in the results
        /// </summary>
        DoNotAddElement = 0,

        /// <summary>
        /// When an error is found in a column, the corresponding object is included in the results, the field has
        /// its default value
        /// </summary>
        AddElement = 1
    }
}