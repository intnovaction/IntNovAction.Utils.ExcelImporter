using System.Collections.Generic;
using System.Linq;

namespace IntNovAction.Utils.ExcelImporter
{
    /// <summary>
    /// The result of <see cref="Importer{TImportInto}.Import"/>
    /// </summary>
    /// <typeparam name="TImportInto">The imported class</typeparam>
    public class ImportResult<TImportInto>
        where TImportInto : class
    {
        /// <summary>Creates an empty result</summary>
        public ImportResult()
        {
            this.ImportedItems = new List<TImportInto>();
            this.Errors = new List<ImportErrorInfo>();
        }

        /// <summary>The imported objects, in the same order as the rows of the Excel</summary>
        public List<TImportInto> ImportedItems { get; set; }

        /// <summary>
        /// <see cref="ImportErrorResult.Ok"/> when there are no errors, <see cref="ImportErrorResult.PartialOk"/> when there are
        /// errors and imported items, and <see cref="ImportErrorResult.Error"/> when there are errors and no imported items
        /// </summary>
        public ImportErrorResult Result
        {
            get
            {
                if (this.Errors.Count == 0)
                {
                    return ImportErrorResult.Ok;
                }
                else if (this.ImportedItems.Count != 0)
                {
                    return ImportErrorResult.PartialOk;
                }

                return ImportErrorResult.Error;

            }
        }

        /// <summary>The errors found (header and cell errors)</summary>
        public List<ImportErrorInfo> Errors { get; set; }
    }
}
