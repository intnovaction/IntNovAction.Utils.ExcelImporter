using ClosedXML.Excel;
using IntNovAction.Utils.ExcelImporter.CellProcessors;
using IntNovAction.Utils.ExcelImporter.ExcelGenerator;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Linq.Expressions;
using System.Reflection;

namespace IntNovAction.Utils.ExcelImporter
{
    /// <summary>
    /// Imports the rows of an Excel sheet into objects of <typeparamref name="TImportInto"/>
    /// </summary>
    /// <typeparam name="TImportInto">The class where we will import into</typeparam>
    public class Importer<TImportInto>
        where TImportInto : class, new()
    {

        private Stream _excelStream;

        /// <summary>
        /// El numero de hoja dentro del workbook
        /// </summary>
        private int _excelSheet = 1;
        private string _excelSheetName = null;

        private readonly BooleanOptions _boolOptions;

        private ErrorStrategy _errorStrategy = ErrorStrategy.DoNotAddElement;

        private readonly List<FieldImportInfo<TImportInto>> _fieldsInfo;
        private readonly List<Action<Dictionary<string, string>, TImportInto>> _customFunctions;

        private int _initialRow = 1;
        private int _initialColumn = 1;
        private int _initialRowForData = 2;

        private DuplicatedColumnStrategy _duplicatedColumStrategy;
        private Expression<Func<TImportInto, int>> _rowIndexExpression;
        private int _lastColumn;

        /// <summary>
        /// Creates an importer. Configure it with the fluent methods and call <see cref="Import"/>.
        /// </summary>
        public Importer()
        {
            this._fieldsInfo = new List<FieldImportInfo<TImportInto>>();
            this._customFunctions = new List<Action<Dictionary<string, string>, TImportInto>>();
            this._boolOptions = new BooleanOptions();
        }


        /// <summary>
        /// Sets the strings used to parse the boolean values
        /// </summary>
        /// <param name="trueStrings">Strings which will cause the field to be true</param>
        /// <param name="falseStrings">Strings which will cause the field to be false</param>
        /// <remarks>Pass <c>null</c> to keep the current list. The comparison ignores case.
        /// The default values of the importer are:
        /// <list type="bullet">
        /// <item>true: y, s, 1, yes, si, sí, true, verdadero</item>
        /// <item>false: n, 0, no, false, falso</item>
        /// </list>
        /// </remarks>
        /// <returns>The importer, to keep configuring it</returns>
        public Importer<TImportInto> SetBooleanOptions(IEnumerable<string> trueStrings = null, IEnumerable<string> falseStrings = null)
        {

            if (trueStrings != null)
            {
                this._boolOptions.TrueStrings.Clear();
                this._boolOptions.TrueStrings.AddRange(trueStrings.ToList());
            }

            if (falseStrings != null)
            {
                this._boolOptions.FalseStrings.Clear();
                this._boolOptions.FalseStrings.AddRange(falseStrings.ToList());
            }

            return this;
        }

        /// <summary>
        /// Sets the excel file the importer will use
        /// </summary>
        /// <param name="excelStream">The XLSX document stream</param>
        /// <returns></returns>
        public Importer<TImportInto> FromExcel(Stream excelStream)
        {
            this._excelStream = excelStream;

            return this;
        }

        /// <summary>
        /// Sets where the header row starts. Data is read from the row below the header.
        /// </summary>
        /// <param name="headerStartColumn">The 1-based column of the first header cell</param>
        /// <param name="headerStartRow">The 1-based row of the header</param>
        /// <returns>The importer, to keep configuring it</returns>
        public Importer<TImportInto> SetInitialCoordinates(int headerStartColumn = 1, int headerStartRow = 1)
        {
            this._initialRow = headerStartRow;
            this._initialRowForData = headerStartRow + 1;
            this._initialColumn = headerStartColumn;

            return this;
        }

        /// <summary>
        /// Same as <see cref="SetInitialCoordinates(int, int)"/>. Kept for backwards compatibility (misspelled name).
        /// </summary>
        /// <param name="headerStartColumn">The 1-based column of the first header cell</param>
        /// <param name="headerStartRow">The 1-based row of the header</param>
        /// <returns>The importer, to keep configuring it</returns>
        [EditorBrowsable(EditorBrowsableState.Never)]
        public Importer<TImportInto> SetInitialCoordintates(int headerStartColumn = 1, int headerStartRow = 1)
        {
            return this.SetInitialCoordinates(headerStartColumn, headerStartRow);
        }

        /// <summary>
        /// Generates an excel that can be used to import data.
        /// The excel is created with the fields configured for the importer
        /// </summary>
        /// <returns>A <see cref="MemoryStream"/> with the XLSX file, positioned at the beginning</returns>
        public Stream GenerateExcel()
        {
            var generator = new Generator<TImportInto>();

            using (var excel = generator.GenerateExcel(this._fieldsInfo))
            {
                return CreateExcelFile(excel);
            }
        }

        /// <summary>
        /// Generates an excel that can be used to import data.
        /// The excel is created with the fields configured for the importer
        /// </summary>
        /// <param name="sampleData">Sample data used to generate rows in the Excel</param>
        /// <returns>A <see cref="MemoryStream"/> with the XLSX file, positioned at the beginning</returns>
        public Stream GenerateExcel(List<TImportInto> sampleData)
        {
            var generator = new Generator<TImportInto>();

            using (var excel = generator.GenerateExcel(this._fieldsInfo))
            {
                if (sampleData != null)
                {
                    AddSampleData(excel, sampleData);
                }
                return CreateExcelFile(excel);
            }
        }

        /// <summary>
        /// Sets the excel file the importer will use
        /// </summary>
        /// <param name="excelStream">The XLSX document stream</param>
        /// <param name="sheetIndex">The 1-based sheet index</param>
        /// <returns></returns>
        public Importer<TImportInto> FromExcel(Stream excelStream, int sheetIndex)
        {
            this._excelStream = excelStream;
            this._excelSheet = sheetIndex;
            return this;
        }

        /// <summary>
        /// Specifies what to do with a row when one of its cells has an invalid value.
        /// The default is <see cref="ErrorStrategy.DoNotAddElement"/>
        /// </summary>
        /// <param name="strategy">The strategy</param>
        /// <returns>The importer, to keep configuring it</returns>
        public Importer<TImportInto> SetErrorStrategy(ErrorStrategy strategy)
        {
            this._errorStrategy = strategy;
            return this;
        }

        /// <summary>
        /// Sets the excel file the importer will use
        /// </summary>
        /// <param name="excelStream">The XLSX document stream</param>
        /// <param name="sheetName">The sheet name (case insensitive)</param>
        /// <returns></returns>
        public Importer<TImportInto> FromExcel(Stream excelStream, string sheetName)
        {
            this._excelStream = excelStream;
            this._excelSheetName = sheetName;
            return this;
        }

        /// <summary>
        /// Perform the importation from the excel
        /// </summary>
        /// <returns>The imported items and the errors found</returns>
        /// <exception cref="ExcelImportException">No stream was set with <c>FromExcel</c></exception>
        /// <exception cref="PropertyTypeNotSupportedException">A mapped property has a type that is not supported</exception>
        public ImportResult<TImportInto> Import()
        {
            var results = new ImportResult<TImportInto>();

            if (this._excelStream == null)
            {
                throw new ExcelImportException($"No excel stream provided, please use the {nameof(this.FromExcel)} method");
            }
            // abrimos el excel
            using (var book = new XLWorkbook(this._excelStream))
            {
                var sheet = GetDataSheet(book);

                // Every Import() starts from scratch, even if the importer is reused
                foreach (var fieldInfo in this._fieldsInfo)
                {
                    fieldInfo.ColumnNumber = 0;
                }

                // LastRowUsed() is null when the sheet has no data
                var lastRowUsed = sheet.LastRowUsed();
                var numdFilas = lastRowUsed?.RowNumber() ?? 0;
                if (numdFilas < this._initialRow)
                {
                    AddSheetEmptyError(results);
                    return results;
                }

                var headerResult = AnalyzeHeaders(sheet, this._fieldsInfo, results.Errors);
                if (headerResult.IsHeaderEmpty)
                {
                    AddSheetEmptyError(results);
                    return results;
                }
                if (!headerResult.IsOk)
                {
                    return results;
                }

                // Everything that does not depend on the row is calculated only once
                var mappedFields = this._fieldsInfo.Where(fInfo => fInfo.ColumnNumber != 0).ToList();
                var processors = new Dictionary<FieldImportInfo<TImportInto>, CellProcessorBase<TImportInto>>();

                var customColumns = this._customFunctions.Any()
                    ? GetCustomForColumns(headerResult)
                    : null;

                var rowIndexProperty = this._rowIndexExpression != null
                    ? Util<TImportInto, int>.GetMemberExpression(this._rowIndexExpression)?.Member as PropertyInfo
                    : null;

                for (int cellRow = this._initialRowForData; cellRow <= numdFilas; cellRow++)
                {
                    // Blank rows between data rows are skipped
                    if (IsDataRowEmpty(sheet.Row(cellRow)))
                    {
                        continue;
                    }

                    var target = new TImportInto();

                    bool isRowOk = true;

                    // Procesamos los campos
                    foreach (var colImportInfo in mappedFields)
                    {
                        var property = colImportInfo.MemberExpr.Member as PropertyInfo;
                        var realTarget = GetTargetObject(target, colImportInfo.MemberExpr);

                        if (property != null)
                        {
                            var cell = sheet.Row(cellRow).Cell(colImportInfo.ColumnNumber);

                            if (!processors.TryGetValue(colImportInfo, out var processor))
                            {
                                processor = GetProperPropertyProcessor(property.PropertyType);
                                processors.Add(colImportInfo, processor);
                            }

                            isRowOk &= processor.SetValueFromExcelToObject(results, realTarget, property, cell);
                        }
                    }

                    if (customColumns != null)
                    {
                        var dicValores = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                        foreach (var kvp in customColumns)
                        {
                            dicValores[kvp.Key] = sheet.Row(cellRow).Cell(kvp.Value).GetString();
                        }
                        foreach (var customFunc in this._customFunctions)
                        {
                            customFunc.Invoke(dicValores, target);
                        }
                    }

                    if (this._rowIndexExpression != null)
                    {
                        rowIndexProperty.SetValue(target, cellRow);
                    }

                    if (isRowOk || this._errorStrategy == ErrorStrategy.AddElement)
                    {
                        results.ImportedItems.Add(target);
                    }
                }

                return results;
            }
        }

        /// <summary>
        /// Header name -> column number for the <see cref="CustomFor"/> dictionary, applying the duplicated columns strategy
        /// </summary>
        private Dictionary<string, int> GetCustomForColumns(HeaderAnalysisResult headerResult)
        {
            var headerNameToColumn = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (var i = this._initialColumn; i <= this._lastColumn; i++)
            {
                var headerName = headerResult.HeaderNames[i - this._initialColumn];
                if (string.IsNullOrWhiteSpace(headerName))
                {
                    // Columns without header are ignored
                    continue;
                }

                if (!headerNameToColumn.ContainsKey(headerName))
                {
                    headerNameToColumn[headerName] = i;
                }
                else
                {
                    if (this._duplicatedColumStrategy == DuplicatedColumnStrategy.TakeLast)
                        headerNameToColumn[headerName] = i;
                    // Si es TakeFirst, no se actualiza
                    // Si es RaiseError, ya se abortó antes
                }
            }
            return headerNameToColumn;
        }

        private static void AddSheetEmptyError(ImportResult<TImportInto> results)
        {
            results.Errors.Add(new ImportErrorInfo()
            {
                ErrorType = ImportErrorType.SheetEmpty
            });
        }

        /// <summary>
        /// A data row is empty when all the cells under the header are empty
        /// </summary>
        private bool IsDataRowEmpty(IXLRow row)
        {
            for (var column = this._initialColumn; column <= this._lastColumn; column++)
            {
                var cell = row.Cell(column);
                if (!cell.IsEmpty() && !string.IsNullOrEmpty(cell.GetString()))
                {
                    return false;
                }
            }
            return true;
        }

        private static Stream CreateExcelFile(XLWorkbook workbook)
        {
            var mStream = new MemoryStream();
            workbook.SaveAs(mStream);
            mStream.Position = 0;
            return mStream;
        }

        internal void AddSampleData(XLWorkbook workbook, List<TImportInto> sampleData)
        {
            if (sampleData == null)
            {
                return;
            }

            var sheet = workbook.Worksheets.First();

            for (var i = 0; i < sampleData.Count; i++)
            {
                var row = sheet.Row(i + 2);

                for (var j = 0; j < _fieldsInfo.Count; j++)
                {
                    var property = _fieldsInfo[j].MemberExpr.Member as PropertyInfo;
                    if (property != null)
                    {
                        // The property may belong to a nested object (p => p.Inner.Prop)
                        var source = GetTargetObject(sampleData[i], _fieldsInfo[j].MemberExpr);
                        if (source == null)
                        {
                            continue;
                        }

                        var cell = row.Cell(j + 1);

                        var processor = GetProperPropertyProcessor(property.PropertyType);
                        processor.SetValueFromObjectToExcel(source, property, cell);
                    }
                }
            }
        }

        /// <summary>
        /// Returns the object that owns the member: <paramref name="root"/> for <c>p =&gt; p.Prop</c>,
        /// <c>root.Inner</c> for <c>p =&gt; p.Inner.Prop</c>, etc.
        /// Walks the expression instead of looking the members up by name, so hidden (<c>new</c>) members work.
        /// </summary>
        private static object GetTargetObject(object root, MemberExpression memberExpr)
        {
            var path = new Stack<MemberInfo>();
            var current = memberExpr.Expression as MemberExpression;
            while (current != null)
            {
                path.Push(current.Member);
                current = current.Expression as MemberExpression;
            }

            var target = root;
            while (path.Count > 0)
            {
                if (target == null)
                {
                    return null;
                }

                var member = path.Pop();
                target = member is PropertyInfo propertyInfo
                    ? propertyInfo.GetValue(target)
                    : ((FieldInfo)member).GetValue(target);
            }
            return target;
        }

        /// <summary>
        /// Specifies what to do when the header has several columns with the same name.
        /// The default is <see cref="DuplicatedColumnStrategy.TakeFirst"/>
        /// </summary>
        /// <param name="duplicatedColumnStrategy">The strategy</param>
        /// <returns>The importer, to keep configuring it</returns>
        public Importer<TImportInto> SetDuplicatedColumnsStrategy(DuplicatedColumnStrategy duplicatedColumnStrategy)
        {
            this._duplicatedColumStrategy = duplicatedColumnStrategy;
            return this;
        }

        private IXLWorksheet GetDataSheet(XLWorkbook book)
        {
            if (!string.IsNullOrWhiteSpace(this._excelSheetName))
            {
                return book.Worksheets.Worksheet(this._excelSheetName);
            }
            return book.Worksheets.Worksheet(this._excelSheet);
        }

        internal CellProcessorBase<TImportInto> GetProperPropertyProcessor(Type propertyType)
        {
            if (propertyType.FullName == typeof(int).FullName)
            {
                return new NumberCellProcessor<int, TImportInto>();
            }
            else if (propertyType.FullName == typeof(int?).FullName)
            {
                return new NumberNullableCellProcessor<int, TImportInto>();
            }
            else if (propertyType.FullName == typeof(decimal).FullName)
            {
                return new NumberCellProcessor<decimal, TImportInto>();
            }
            else if (propertyType.FullName == typeof(decimal?).FullName)
            {
                return new NumberNullableCellProcessor<decimal, TImportInto>();
            }
            else if (propertyType.FullName == typeof(float).FullName)
            {
                return new NumberCellProcessor<float, TImportInto>();
            }
            else if (propertyType.FullName == typeof(float?).FullName)
            {
                return new NumberNullableCellProcessor<float, TImportInto>();
            }
            else if (propertyType.FullName == typeof(DateTime).FullName)
            {
                return new DateCellProcessor<TImportInto>(false);
            }
            else if (propertyType.FullName == typeof(DateTime?).FullName)
            {
                return new DateCellProcessor<TImportInto>(true);
            }
            else if (propertyType.FullName == typeof(string).FullName)
            {
                return new StringCellProcessor<TImportInto>();
            }
            else if (propertyType.FullName == typeof(Boolean).FullName)
            {
                return new BooleanCellProcessor<TImportInto>(false, this._boolOptions);
            }
            else if (propertyType.FullName == typeof(Boolean?).FullName)
            {
                return new BooleanCellProcessor<TImportInto>(true, this._boolOptions);
            }

            throw new PropertyTypeNotSupportedException($"The processor for {propertyType.FullName} is not implemented");
        }


        class HeaderAnalysisResult
        {
            public List<string> HeaderNames { get; private set; } = new List<string>();
            public bool IsOk { get; set; }
            public bool IsHeaderEmpty { get; set; }
        }

        private HeaderAnalysisResult AnalyzeHeaders(IXLWorksheet sheet,
            List<FieldImportInfo<TImportInto>> fieldsInfo,
            List<ImportErrorInfo> errors)
        {
            var result = new HeaderAnalysisResult();


            bool hasDuplicated = false;

            // Header names are compared ignoring case, so "Name" and "NAME" are the same (duplicated) column
            var columnNames = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            var firstRow = sheet.Row(this._initialRow);

            var column = this._initialColumn;
            var lastCellUsed = firstRow.LastCellUsed();
            if (lastCellUsed == null || lastCellUsed.Address.ColumnNumber < this._initialColumn)
            {
                result.IsHeaderEmpty = true;
                return result;
            }

            this._lastColumn = lastCellUsed.Address.ColumnNumber;
            while (column <= _lastColumn)
            {

                var cell = firstRow.Cell(column);

                result.HeaderNames.Add(cell.GetValue<string>());

                // Columns without header are ignored
                if (cell.TryGetValue<string>(out string header) && !string.IsNullOrWhiteSpace(header))
                {
                    if (columnNames.ContainsKey(header))
                    {
                        hasDuplicated = hasDuplicated | true;

                        errors.Add(new ImportErrorInfo()
                        {
                            ErrorType = ImportErrorType.DuplicatedColumn,
                            Column = cell.Address.ColumnNumber,
                            ColumnName = cell.Address.ColumnLetter,
                            CellValue = header,
                            Row = cell.Address.RowNumber
                        });
                        if (this._duplicatedColumStrategy == DuplicatedColumnStrategy.TakeLast)
                        {
                            columnNames[header] = column;
                        }
                    }
                    else
                    {
                        columnNames.Add(header, column);
                    }
                }
                column++;
            }



            if (hasDuplicated && this._duplicatedColumStrategy == DuplicatedColumnStrategy.RaiseError)
            {
                result.IsOk = false;
                return result;
            }

            foreach (var fieldInfo in fieldsInfo)
            {
                if (columnNames.TryGetValue(fieldInfo.ColumnName, out var columnNumber))
                {
                    fieldInfo.ColumnNumber = columnNumber;
                }

                if (fieldInfo.ColumnNumber == 0)
                {
                    errors.Add(new ImportErrorInfo()
                    {
                        ErrorType = ImportErrorType.ColumnNotFound,
                        ColumnName = fieldInfo.ColumnName
                    });
                }
            }

            result.IsOk = true;
            return result;
        }

        /// <summary>
        /// Maps a column of the excel to a property of <typeparamref name="TImportInto"/>
        /// </summary>
        /// <param name="memberAccessor">The property to fill, e.g. <c>p =&gt; p.Name</c> or <c>p =&gt; p.Address.City</c></param>
        /// <param name="columnName">The header text of the column (case insensitive)</param>
        /// <returns>The importer, to keep configuring it</returns>
        /// <exception cref="ArgumentNullException"><paramref name="memberAccessor"/> is null</exception>
        /// <exception cref="ArgumentException">The expression is not a writable property of the parameter
        /// (or of a nested object), or <paramref name="columnName"/> is empty</exception>
        public Importer<TImportInto> For(Expression<Func<TImportInto, object>> memberAccessor, string columnName)
        {
            if (memberAccessor == null)
            {
                throw new ArgumentNullException(nameof(memberAccessor));
            }

            if (string.IsNullOrWhiteSpace(columnName))
            {
                throw new ArgumentException("The column name cannot be empty", nameof(columnName));
            }

            var fInfo = new FieldImportInfo<TImportInto>(memberAccessor)
            {
                ColumnName = columnName
            };

            ValidateMemberExpression(memberAccessor, fInfo.MemberExpr);

            this._fieldsInfo.Add(fInfo);

            return this;
        }

        /// <summary>
        /// Checks that the expression is like <c>p =&gt; p.Prop</c> or <c>p =&gt; p.Nested.Prop</c> and that Prop has a setter
        /// </summary>
        private static void ValidateMemberExpression(LambdaExpression memberAccessor, MemberExpression memberExpr)
        {
            if (!(memberExpr?.Member is PropertyInfo property))
            {
                throw new ArgumentException(
                    $"The expression '{memberAccessor}' must be a property access, like p => p.Name or p => p.Address.City (fields and methods are not supported)",
                    nameof(memberAccessor));
            }

            Expression current = memberExpr.Expression;
            while (current is MemberExpression parent)
            {
                current = parent.Expression;
            }
            if (!(current is ParameterExpression))
            {
                throw new ArgumentException(
                    $"The expression '{memberAccessor}' must start with the lambda parameter, like p => p.Name",
                    nameof(memberAccessor));
            }

            if (!property.CanWrite)
            {
                throw new ArgumentException(
                    $"The property '{property.DeclaringType?.Name}.{property.Name}' has no setter",
                    nameof(memberAccessor));
            }
        }

        /// <summary>
        /// Registers an action that runs for every data row, after the <see cref="For"/> mappings.
        /// </summary>
        /// <param name="customFunction">Receives a dictionary with the text of every column of the row
        /// (key: header text, value: cell text) and the object being filled</param>
        /// <returns>The importer, to keep configuring it</returns>
        public Importer<TImportInto> CustomFor(
            Action<Dictionary<string, string>, TImportInto> customFunction)
        {
            this._customFunctions.Add(customFunction);
            return this;
        }

        /// <summary>
        /// Fill the property with the row index (the 1-based Excel row number)
        /// </summary>
        /// <param name="memberAccessor">The <see cref="int"/> property to fill</param>
        /// <returns>The importer, to keep configuring it</returns>
        public Importer<TImportInto> SetRowIndex(Expression<Func<TImportInto, int>> memberAccessor)
        {
            this._rowIndexExpression = memberAccessor;
            return this;
        }


    }
}
