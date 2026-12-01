using ClosedXML.Excel;
using FluentAssertions;
using IntNovAction.Utils.ExcelImporter.Tests.SampleClasses;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;

namespace IntNovAction.Utils.ExcelImporter.Tests
{
    /// <summary>
    /// Tests for the behaviour changes of version 3.0
    /// </summary>
    [TestClass]
    public class BehaviorChanges_Should
    {
        private static MemoryStream CreateExcel(Action<IXLWorksheet> fill)
        {
            using (var workbook = new XLWorkbook())
            {
                var sheet = workbook.AddWorksheet("Data");
                fill(sheet);

                var stream = new MemoryStream();
                workbook.SaveAs(stream);
                stream.Position = 0;
                return stream;
            }
        }

        // A. Empty sheet / empty header

        [TestMethod]
        public void Return_SheetEmpty_Error_When_The_Sheet_Is_Empty()
        {
            using (var stream = CreateExcel(sheet => { }))
            {
                var result = new Importer<SampleImportInto>()
                    .FromExcel(stream)
                    .For(p => p.IntColumn, "Int Column")
                    .Import();

                result.Result.Should().Be(ImportErrorResult.Error);
                result.Errors.Should().ContainSingle()
                    .Which.ErrorType.Should().Be(ImportErrorType.SheetEmpty);
                result.ImportedItems.Should().BeEmpty();
            }
        }

        [TestMethod]
        public void Return_SheetEmpty_Error_When_The_Header_Row_Is_Empty()
        {
            using (var stream = CreateExcel(sheet =>
            {
                sheet.Cell(3, 1).Value = "Int Column";
                sheet.Cell(4, 1).Value = 1;
            }))
            {
                // The header is expected in row 1, which is empty
                var result = new Importer<SampleImportInto>()
                    .FromExcel(stream)
                    .For(p => p.IntColumn, "Int Column")
                    .Import();

                result.Errors.Should().ContainSingle()
                    .Which.ErrorType.Should().Be(ImportErrorType.SheetEmpty);
                result.ImportedItems.Should().BeEmpty();
            }
        }

        [TestMethod]
        public void Return_SheetEmpty_Error_When_The_Data_Ends_Before_The_Header_Row()
        {
            using (var stream = CreateExcel(sheet => sheet.Cell(1, 1).Value = "Title"))
            {
                var result = new Importer<SampleImportInto>()
                    .FromExcel(stream)
                    .SetInitialCoordinates(headerStartColumn: 1, headerStartRow: 5)
                    .For(p => p.IntColumn, "Int Column")
                    .Import();

                result.Errors.Should().ContainSingle()
                    .Which.ErrorType.Should().Be(ImportErrorType.SheetEmpty);
            }
        }

        // B. Reused importer

        [TestMethod]
        public void Not_Reuse_Column_Positions_From_A_Previous_Import()
        {
            var importer = new Importer<SampleImportInto>()
                .For(p => p.StringColumn, "Name")
                .For(p => p.IntColumn, "Age");

            using (var first = CreateExcel(sheet =>
            {
                sheet.Cell(1, 1).Value = "Name";
                sheet.Cell(1, 2).Value = "Age";
                sheet.Cell(2, 1).Value = "Ana";
                sheet.Cell(2, 2).Value = 30;
            }))
            {
                importer.FromExcel(first).Import().Result.Should().Be(ImportErrorResult.Ok);
            }

            using (var second = CreateExcel(sheet =>
            {
                sheet.Cell(1, 1).Value = "Age";
                sheet.Cell(1, 2).Value = "Other";
                sheet.Cell(2, 1).Value = 7;
                sheet.Cell(2, 2).Value = "zzz";
            }))
            {
                var result = importer.FromExcel(second).Import();

                result.Errors.Should().ContainSingle(e => e.ErrorType == ImportErrorType.ColumnNotFound && e.ColumnName == "Name");
                result.ImportedItems.Should().ContainSingle();
                result.ImportedItems[0].StringColumn.Should().BeNull();
                result.ImportedItems[0].IntColumn.Should().Be(7);
            }
        }

        // C. Headers

        [TestMethod]
        public void Ignore_Empty_Header_Cells()
        {
            using (var stream = CreateExcel(sheet =>
            {
                sheet.Cell(1, 1).Value = "String Column";
                sheet.Cell(1, 3).Value = "Int Column";
                sheet.Cell(1, 5).Value = "Other";
                sheet.Cell(2, 1).Value = "Ana";
                sheet.Cell(2, 2).Value = "no header";
                sheet.Cell(2, 3).Value = 3;
            }))
            {
                var dictionaryKeys = new List<string>();

                var result = new Importer<SampleImportInto>()
                    .SetDuplicatedColumnsStrategy(DuplicatedColumnStrategy.RaiseError)
                    .FromExcel(stream)
                    .For(p => p.StringColumn, "String Column")
                    .For(p => p.IntColumn, "Int Column")
                    .CustomFor((values, target) => dictionaryKeys.AddRange(values.Keys))
                    .Import();

                result.Result.Should().Be(ImportErrorResult.Ok);
                result.ImportedItems.Should().ContainSingle();
                result.ImportedItems[0].IntColumn.Should().Be(3);
                dictionaryKeys.Should().BeEquivalentTo("String Column", "Int Column", "Other");
            }
        }

        [TestMethod]
        public void Detect_Duplicated_Columns_Ignoring_Case()
        {
            using (var stream = CreateExcel(sheet =>
            {
                sheet.Cell(1, 1).Value = "NAME";
                sheet.Cell(1, 2).Value = "name";
                sheet.Cell(2, 1).Value = "first";
                sheet.Cell(2, 2).Value = "last";
            }))
            {
                string customValue = null;

                var result = new Importer<SampleImportInto>()
                    .SetDuplicatedColumnsStrategy(DuplicatedColumnStrategy.TakeLast)
                    .FromExcel(stream)
                    .For(p => p.StringColumn, "Name")
                    .CustomFor((values, target) => customValue = values["Name"])
                    .Import();

                result.Errors.Should().ContainSingle()
                    .Which.ErrorType.Should().Be(ImportErrorType.DuplicatedColumn);
                result.ImportedItems[0].StringColumn.Should().Be("last");
                customValue.Should().Be("last");
            }
        }

        [TestMethod]
        public void CustomFor_Dictionary_Ignores_Case()
        {
            using (var stream = CreateExcel(sheet =>
            {
                sheet.Cell(1, 1).Value = "Customer Name";
                sheet.Cell(2, 1).Value = "Ana";
            }))
            {
                var result = new Importer<SampleImportInto>()
                    .FromExcel(stream)
                    .CustomFor((values, target) => target.StringColumn = values["customer name"])
                    .Import();

                result.ImportedItems[0].StringColumn.Should().Be("Ana");
            }
        }

        [TestMethod]
        public void Match_Headers_And_Booleans_Regardless_Of_The_Current_Culture()
        {
            var previousCulture = CultureInfo.CurrentCulture;
            try
            {
                // In Turkish, "I".ToLower() is "ı", so culture-aware comparisons fail
                CultureInfo.CurrentCulture = new CultureInfo("tr-TR");

                using (var stream = CreateExcel(sheet =>
                {
                    sheet.Cell(1, 1).Value = "INT COLUMN";
                    sheet.Cell(1, 2).Value = "BOOLEAN COLUMN";
                    sheet.Cell(2, 1).Value = 1;
                    sheet.Cell(2, 2).Value = "SI";
                }))
                {
                    var result = new Importer<SampleImportInto>()
                        .FromExcel(stream)
                        .For(p => p.IntColumn, "int column")
                        .For(p => p.BooleanColumn, "boolean column")
                        .Import();

                    result.Result.Should().Be(ImportErrorResult.Ok);
                    result.ImportedItems[0].IntColumn.Should().Be(1);
                    result.ImportedItems[0].BooleanColumn.Should().BeTrue();
                }
            }
            finally
            {
                CultureInfo.CurrentCulture = previousCulture;
            }
        }

        // D. For() validation

        [TestMethod]
        public void For_Rejects_Expressions_That_Are_Not_Properties()
        {
            var importer = new Importer<FieldAndReadOnlyClass>();

            Action method = () => importer.For(p => p.Name.Trim(), "Name");
            Action field = () => importer.For(p => p.Field, "Field");
            Action readOnly = () => importer.For(p => p.ReadOnly, "ReadOnly");
            Action notFromParameter = () => importer.For(p => FieldAndReadOnlyClass.Static, "Static");

            method.Should().Throw<ArgumentException>().Which.ParamName.Should().Be("memberAccessor");
            field.Should().Throw<ArgumentException>().Which.ParamName.Should().Be("memberAccessor");
            readOnly.Should().Throw<ArgumentException>().WithMessage("*has no setter*");
            notFromParameter.Should().Throw<ArgumentException>().Which.ParamName.Should().Be("memberAccessor");
        }

        [TestMethod]
        public void For_Rejects_Null_Or_Empty_Arguments()
        {
            var importer = new Importer<SampleImportInto>();

            Action nullExpression = () => importer.For(null, "Name");
            Action nullColumn = () => importer.For(p => p.StringColumn, null);
            Action emptyColumn = () => importer.For(p => p.StringColumn, " ");

            nullExpression.Should().Throw<ArgumentNullException>();
            nullColumn.Should().Throw<ArgumentException>().Which.ParamName.Should().Be("columnName");
            emptyColumn.Should().Throw<ArgumentException>().Which.ParamName.Should().Be("columnName");
        }

        [TestMethod]
        public void For_Accepts_Nested_Properties_And_Private_Setters()
        {
            Action nested = () => new Importer<ClassWithInnerClass>().For(p => p.Inner.PropInt, "Inner");
            Action privateSetter = () => new Importer<FieldAndReadOnlyClass>().For(p => p.PrivateSetter, "Private");

            nested.Should().NotThrow();
            privateSetter.Should().NotThrow();
        }

        // E. Blank rows

        [TestMethod]
        public void Skip_Blank_Rows_Inside_The_Data()
        {
            using (var stream = CreateExcel(sheet =>
            {
                sheet.Cell(1, 1).Value = "String Column";
                sheet.Cell(1, 2).Value = "Int Column";
                sheet.Cell(2, 1).Value = "Ana";
                sheet.Cell(2, 2).Value = 1;
                // row 3 is blank, row 4 has only an empty string
                sheet.Cell(4, 1).Value = "";
                sheet.Cell(5, 1).Value = "Luis";
                sheet.Cell(5, 2).Value = 2;
                // a note outside the table does not make the row a data row
                sheet.Cell(6, 4).Value = "note";
            }))
            {
                var result = new Importer<SampleImportInto>()
                    .SetErrorStrategy(ErrorStrategy.AddElement)
                    .FromExcel(stream)
                    .For(p => p.StringColumn, "String Column")
                    .For(p => p.IntColumn, "Int Column")
                    .SetRowIndex(p => p.RowIndex)
                    .Import();

                result.Result.Should().Be(ImportErrorResult.Ok);
                result.ImportedItems.Select(p => p.RowIndex).Should().Equal(2, 5);
                result.ImportedItems.Select(p => p.StringColumn).Should().Equal("Ana", "Luis");
            }
        }
    }
}
