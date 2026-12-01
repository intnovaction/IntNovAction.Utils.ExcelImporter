using ClosedXML.Excel;
using FluentAssertions;
using IntNovAction.Utils.ExcelImporter.Tests.SampleClasses;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace IntNovAction.Utils.ExcelImporter.Tests
{
    /// <summary>
    /// Regression tests for the fixes made in the 2.x code review.
    /// </summary>
    [TestClass]
    public class Improvements_Should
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

        [TestMethod]
        public void GenerateExcel_Returns_Stream_Positioned_At_Start()
        {
            var importer = new Importer<SampleImportInto>()
                .For(p => p.IntColumn, "Int Column");

            using (var stream = importer.GenerateExcel())
            {
                stream.Position.Should().Be(0);

                using (var copy = new MemoryStream())
                {
                    stream.CopyTo(copy);
                    copy.Length.Should().Be(stream.Length).And.BeGreaterThan(0);
                }
            }
        }

        [TestMethod]
        public void GenerateExcel_With_SampleData_Returns_Stream_Positioned_At_Start()
        {
            var importer = new Importer<SampleImportInto>()
                .For(p => p.IntColumn, "Int Column");

            using (var stream = importer.GenerateExcel(new List<SampleImportInto> { new SampleImportInto { IntColumn = 1 } }))
            {
                stream.Position.Should().Be(0);
            }
        }

        [TestMethod]
        public void GenerateExcel_With_SampleData_Supports_Nested_Properties()
        {
            var importer = new Importer<ClassWithInnerClass>()
                .For(p => p.Inner.PropInt, "Inner Column")
                .For(p => p.TestInt, "Base Column");

            var sample = new ClassWithInnerClass { TestInt = 2 };
            sample.Inner.PropInt = 7;

            using (var stream = importer.GenerateExcel(new List<ClassWithInnerClass> { sample }))
            using (var book = new XLWorkbook(stream))
            {
                var sheet = book.Worksheet(1);
                sheet.Cell(2, 1).GetValue<int>().Should().Be(7);
                sheet.Cell(2, 2).GetValue<int>().Should().Be(2);
            }
        }

        [TestMethod]
        public void GenerateExcel_With_SampleData_Leaves_Cell_Empty_When_Nested_Object_Is_Null()
        {
            var importer = new Importer<ClassWithNullableInner>()
                .For(p => p.Inner.PropInt, "Inner Column")
                .For(p => p.Name, "Name");

            var sample = new ClassWithNullableInner { Inner = null, Name = "No inner" };

            using (var stream = importer.GenerateExcel(new List<ClassWithNullableInner> { sample }))
            using (var book = new XLWorkbook(stream))
            {
                var sheet = book.Worksheet(1);
                sheet.Cell(2, 1).IsEmpty().Should().BeTrue();
                sheet.Cell(2, 2).GetString().Should().Be("No inner");
            }
        }

        [TestMethod]
        public void Import_Nested_Property_When_Parent_Property_Is_Hidden_With_New()
        {
            using (var stream = CreateExcel(sheet =>
            {
                sheet.Cell(1, 1).Value = "Inner Column";
                sheet.Cell(1, 2).Value = "Base Column";
                sheet.Cell(2, 1).Value = 5;
                sheet.Cell(2, 2).Value = 6;
            }))
            {
                var result = new Importer<DerivedWithHiddenInner>()
                    .FromExcel(stream)
                    .For(p => p.Inner.PropInt, "Inner Column")
                    .For(p => p.TestInt, "Base Column")
                    .Import();

                result.Result.Should().Be(ImportErrorResult.Ok);
                result.ImportedItems.Should().HaveCount(1);
                result.ImportedItems[0].Inner.PropInt.Should().Be(5);
                result.ImportedItems[0].TestInt.Should().Be(6);
            }
        }

        [TestMethod]
        public void Import_Does_Not_Close_The_Caller_Stream()
        {
            using (var stream = CreateExcel(sheet =>
            {
                sheet.Cell(1, 1).Value = "Int Column";
                sheet.Cell(2, 1).Value = 1;
            }))
            {
                new Importer<SampleImportInto>()
                    .FromExcel(stream)
                    .For(p => p.IntColumn, "Int Column")
                    .Import();

                stream.CanRead.Should().BeTrue();
            }
        }

        [TestMethod]
        public void CustomFor_Receives_The_Values_Of_Each_Row()
        {
            using (var stream = CreateExcel(sheet =>
            {
                sheet.Cell(1, 1).Value = "Code";
                sheet.Cell(1, 2).Value = "Extra";
                sheet.Cell(2, 1).Value = "A";
                sheet.Cell(2, 2).Value = "first";
                sheet.Cell(3, 1).Value = "B";
                sheet.Cell(3, 2).Value = "second";
            }))
            {
                var result = new Importer<SampleImportInto>()
                    .FromExcel(stream)
                    .For(p => p.StringColumn, "Code")
                    .CustomFor((values, target) => target.CustomColum = values["Code"] + "-" + values["Extra"])
                    .Import();

                result.ImportedItems.Select(p => p.CustomColum)
                    .Should().Equal("A-first", "B-second");
            }
        }

        [TestMethod]
        public void Result_Is_Computed_From_Errors_And_Items()
        {
            var result = new ImportResult<SampleImportInto>();
            result.Result.Should().Be(ImportErrorResult.Ok);

            result.Errors.Add(new ImportErrorInfo());
            result.Result.Should().Be(ImportErrorResult.Error);

            result.ImportedItems.Add(new SampleImportInto());
            result.Result.Should().Be(ImportErrorResult.PartialOk);
        }

        [TestMethod]
        public void Import_Without_Stream_Throws_Public_ExcelImportException()
        {
            typeof(ExcelImportException).IsPublic.Should().BeTrue();

            Action act = () => new Importer<SampleImportInto>()
                .For(p => p.IntColumn, "Int Column")
                .Import();

            act.Should().Throw<ExcelImportException>();
        }

        [TestMethod]
        public void Import_Unsupported_Type_Throws_PropertyTypeNotSupportedException()
        {
            typeof(PropertyTypeNotSupportedException).IsPublic.Should().BeTrue();

            using (var stream = CreateExcel(sheet =>
            {
                sheet.Cell(1, 1).Value = "Long";
                sheet.Cell(2, 1).Value = 1;
            }))
            {
                Action act = () => new Importer<FieldAndReadOnlyClass>()
                    .FromExcel(stream)
                    .For(p => p.UnsupportedType, "Long")
                    .Import();

                // Still a NotImplementedException, so existing catch blocks keep working
                act.Should().Throw<PropertyTypeNotSupportedException>()
                    .Which.Should().BeAssignableTo<NotImplementedException>();
            }
        }

        [TestMethod]
        public void SetInitialCoordinates_Behaves_Like_The_Old_Misspelled_Method()
        {
            Func<Func<Importer<SampleImportInto>, Importer<SampleImportInto>>, ImportResult<SampleImportInto>> import = configure =>
            {
                using (var stream = CreateExcel(sheet =>
                {
                    sheet.Cell(1, 1).Value = "Report title";
                    sheet.Cell(3, 2).Value = "Int Column";
                    sheet.Cell(4, 2).Value = 42;
                }))
                {
                    var importer = new Importer<SampleImportInto>()
                        .FromExcel(stream)
                        .For(p => p.IntColumn, "Int Column")
                        .SetRowIndex(p => p.RowIndex);

                    return configure(importer).Import();
                }
            };

            var newResult = import(i => i.SetInitialCoordinates(headerStartColumn: 2, headerStartRow: 3));
            var oldResult = import(i => i.SetInitialCoordintates(headerStartColumn: 2, headerStartRow: 3));

            newResult.Result.Should().Be(ImportErrorResult.Ok);
            newResult.ImportedItems.Should().HaveCount(1);
            newResult.ImportedItems[0].IntColumn.Should().Be(42);
            newResult.ImportedItems[0].RowIndex.Should().Be(4);

            oldResult.ImportedItems.Should().HaveCount(1);
            oldResult.ImportedItems[0].IntColumn.Should().Be(42);
            oldResult.ImportedItems[0].RowIndex.Should().Be(4);
        }
    }
}
