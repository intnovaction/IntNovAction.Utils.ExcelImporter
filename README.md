# IntNovAction.Utils.ExcelImporter

[![CI](https://github.com/intnovaction/IntNovAction.Utils.ExcelImporter/actions/workflows/ci.yml/badge.svg?branch=master)](https://github.com/intnovaction/IntNovAction.Utils.ExcelImporter/actions/workflows/ci.yml)
[![NuGet](https://img.shields.io/nuget/v/IntNovAction.Utils.ExcelImporter.svg)](https://www.nuget.org/packages/IntNovAction.Utils.ExcelImporter)
[![NuGet downloads](https://img.shields.io/nuget/dt/IntNovAction.Utils.ExcelImporter.svg)](https://www.nuget.org/packages/IntNovAction.Utils.ExcelImporter)
[![.NET Standard 2.0](https://img.shields.io/badge/.NET%20Standard-2.0-512BD4.svg)](https://learn.microsoft.com/dotnet/standard/net-standard)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](https://github.com/intnovaction/IntNovAction.Utils.ExcelImporter/blob/master/LICENSE.txt)

Import the rows of an Excel sheet (`.xlsx`) into a list of your own classes (POCOs) with a small fluent API: you say which column goes into which property, call `Import()`, and get back the imported objects **plus a list of errors per cell** instead of an exception at the first bad value. The same mapping can generate the Excel template your users have to fill in.

It is built on [ClosedXML](https://github.com/ClosedXML/ClosedXML), targets .NET Standard 2.0 (so it can be used from .NET Framework, .NET Core and .NET 5+), and is an open source project developed and maintained by [IntNovAction](https://www.intnovaction.com).

## Table of contents

- [Features](#features)
- [Installation](#installation)
- [Quick start](#quick-start)
- [Using it in ASP.NET Core](#using-it-in-aspnet-core)
- [Feature guide](#feature-guide)
  - [Mapping columns](#mapping-columns)
  - [Choosing the sheet](#choosing-the-sheet)
  - [Header in another position](#header-in-another-position)
  - [Supported types and conversions](#supported-types-and-conversions)
  - [Boolean values](#boolean-values)
  - [Errors and the error strategy](#errors-and-the-error-strategy)
  - [Duplicated columns](#duplicated-columns)
  - [Nested objects](#nested-objects)
  - [Row number](#row-number)
  - [Custom logic per row (`CustomFor`)](#custom-logic-per-row-customfor)
  - [Generating the Excel template](#generating-the-excel-template)
- [Options reference](#options-reference)
- [Complete example](#complete-example)
- [Common errors and pitfalls](#common-errors-and-pitfalls)
- [Upgrading from 2.x](#upgrading-from-2x)
- [Need help?](#need-help)
- [Contributing](#contributing)
- [License](#license)

## Features

- Fluent, strongly typed mapping: `.For(p => p.Name, "Customer name")`.
- Header matching that ignores case; empty header cells and blank rows are skipped.
- `int`, `decimal`, `float`, `DateTime`, `bool` (and their nullable versions) and `string` properties.
- Nested objects: `.For(p => p.Address.City, "City")`.
- Per-cell error reporting (row, column, value and error type) and an overall `Ok` / `PartialOk` / `Error` result.
- Choose whether rows with errors are discarded or kept.
- Sheet by position or by name, and header in any row/column.
- Configurable texts for booleans (`yes`/`no`, `sí`/`no`, `1`/`0`...).
- Strategies for duplicated header columns.
- The Excel row number can be stored in a property.
- `CustomFor` hook to run your own code for every row, with all the cells of the row.
- Generates the Excel template for the mapping, optionally with sample rows.

## Installation

.NET CLI:

```shell
dotnet add package IntNovAction.Utils.ExcelImporter
```

Package Manager Console (Visual Studio):

```powershell
Install-Package IntNovAction.Utils.ExcelImporter
```

`PackageReference` in your `.csproj`:

```xml
<PackageReference Include="IntNovAction.Utils.ExcelImporter" Version="3.0.0" />
```

## Quick start

Given an Excel file like this one:

|   | A     | B                 | C            | D       | E      |
|---|-------|-------------------|--------------|---------|--------|
| 1 | Name  | Email             | Sign-up date | Balance | Active |
| 2 | Ana   | ana@example.com   | 15/01/2024   | 120.50  | yes    |
| 3 | Luis  | luis@example.com  |              | 0       | no     |

Create a class with the properties you want to fill:

```csharp
public class Customer
{
    public string Name { get; set; }
    public string Email { get; set; }
    public DateTime? SignUpDate { get; set; }
    public decimal Balance { get; set; }
    public bool Active { get; set; }
}
```

Map the columns, import, check the errors and use the result:

```csharp
using System.Text.Json;
using IntNovAction.Utils.ExcelImporter;

using (var stream = File.OpenRead("customers.xlsx"))
{
    var result = new Importer<Customer>()
        .FromExcel(stream)                        // first sheet
        .For(c => c.Name, "Name")
        .For(c => c.Email, "Email")
        .For(c => c.SignUpDate, "Sign-up date")
        .For(c => c.Balance, "Balance")
        .For(c => c.Active, "Active")
        .Import();

    foreach (var error in result.Errors)
    {
        Console.WriteLine($"{error.ErrorType} in cell {error.ColumnName}{error.Row}: '{error.CellValue}'");
    }

    Console.WriteLine($"{result.Result}: {result.ImportedItems.Count} customers imported");

    // Save the result (or return it, store it in a database...)
    File.WriteAllText("customers.json", JsonSerializer.Serialize(result.ImportedItems));
}
```

`Import()` does not throw because of bad cell values: it collects them in `result.Errors`. By default, a row with any invalid cell is left out of `ImportedItems` (see [Errors and the error strategy](#errors-and-the-error-strategy)).

## Using it in ASP.NET Core

Keep the mapping in one place and create **a new importer for each import** (the importer stores the stream you pass to `FromExcel` and is not thread-safe, so do not register it as a singleton):

```csharp
public static class CustomerImport
{
    public const string XlsxContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

    public static Importer<Customer> CreateImporter() => new Importer<Customer>()
        .For(c => c.Name, "Name")
        .For(c => c.Email, "Email")
        .For(c => c.SignUpDate, "Sign-up date")
        .For(c => c.Balance, "Balance")
        .For(c => c.Active, "Active");
}
```

### Controller

```csharp
[ApiController]
[Route("api/customers")]
public class CustomersController : ControllerBase
{
    // POST api/customers/import (multipart/form-data, field "file")
    [HttpPost("import")]
    public ActionResult<List<Customer>> Import(IFormFile file)
    {
        if (file == null || file.Length == 0)
        {
            return BadRequest("Upload an .xlsx file");
        }

        using (var stream = file.OpenReadStream())
        {
            var result = CustomerImport.CreateImporter()
                .FromExcel(stream)
                .Import();

            if (result.Result != ImportErrorResult.Ok)
            {
                return BadRequest(result.Errors);
            }

            // Save result.ImportedItems in your database here
            return Ok(result.ImportedItems);
        }
    }

    // GET api/customers/template
    [HttpGet("template")]
    public IActionResult Template()
    {
        var stream = CustomerImport.CreateImporter().GenerateExcel();
        return File(stream, CustomerImport.XlsxContentType, "customers.xlsx");
    }
}
```

### Minimal API

```csharp
app.MapPost("/customers/import", (IFormFile file) =>
{
    using (var stream = file.OpenReadStream())
    {
        var result = CustomerImport.CreateImporter().FromExcel(stream).Import();

        return result.Result == ImportErrorResult.Ok
            ? Results.Ok(result.ImportedItems)
            : Results.BadRequest(result.Errors);
    }
})
.DisableAntiforgery(); // .NET 8+: form/file endpoints require an antiforgery token unless you disable it (or send one)

app.MapGet("/customers/template", () =>
    Results.File(CustomerImport.CreateImporter().GenerateExcel(), CustomerImport.XlsxContentType, "customers.xlsx"));
```

Upload it with, for example, `curl -F "file=@customers.xlsx" https://localhost:5001/customers/import`.

`ImportErrorInfo.ErrorType` is serialised as a number (`2` for `ColumnNotFound`). Add `JsonStringEnumConverter` to the JSON options if you prefer the names.

## Feature guide

### Mapping columns

`For` links a property to the text of a header cell. The comparison ignores case (and does not depend on the culture), so `"name"` finds a column called `Name`. Columns of the Excel that you do not map, and columns with an empty header cell, are ignored.

```csharp
var importer = new Importer<Customer>()
    .For(c => c.Name, "Customer name")
    .For(c => c.Email, "E-mail");
```

If a mapped column is not in the header, the import goes on: you get a `ColumnNotFound` error and that property keeps its default value.

`For` checks the expression when you call it: it throws an `ArgumentException` if it is not a property with a setter (`p => p.Name.Trim()`, a field or a read-only property), or if the column name is empty. Private setters are fine.

### Choosing the sheet

```csharp
importer.FromExcel(stream);              // first sheet
importer.FromExcel(stream, 2);           // second sheet (1-based)
importer.FromExcel(stream, "Customers"); // by name (ignores case)
```

If the sheet does not exist, ClosedXML throws an `ArgumentException`.

### Header in another position

By default the header is in row 1, starting at column A, and the data starts in the next row. If your file has a title or the table starts further to the right, use `SetInitialCoordinates`:

```csharp
// Header in row 3, starting at column B; data from row 4
importer.SetInitialCoordinates(headerStartColumn: 2, headerStartRow: 3);
```

> `SetInitialCoordintates` (with the typo) still works: it is the name used up to version 2.3.

### Supported types and conversions

| Property type | Valid cell values | Empty cell |
|---|---|---|
| `string` | Anything (the cell text) | `null` |
| `int`, `decimal`, `float` | Numbers, or text that can be parsed as a number | Error (`InvalidValue`) |
| `int?`, `decimal?`, `float?` | Same | `null` |
| `DateTime` | Excel dates, date serial numbers, or text that can be parsed as a date | Error (`InvalidValue`) |
| `DateTime?` | Same | `null` |
| `bool` | Excel `TRUE`/`FALSE`, or one of the [boolean texts](#boolean-values) | Error (`InvalidValue`) |
| `bool?` | Same | `null` |

- A number with decimals in an `int` column (`2.7`) is an `InvalidValue` error: it is not rounded.
- **Text** cells with numbers or dates (for example `"1234,5"` or `"15/03/2024"`) are parsed with the culture of the current thread (`CultureInfo.CurrentCulture`). Real number and date cells do not depend on the culture.
- Any other property type (`long`, `double`, `Guid`, enums, ...) throws a `PropertyTypeNotSupportedException` when the first data row is read. Use `CustomFor` to fill them (see the [complete example](#complete-example)).

### Boolean values

Out of the box these texts are accepted (ignoring case), besides real `TRUE`/`FALSE` cells:

- true: `y`, `s`, `1`, `yes`, `si`, `sí`, `true`, `verdadero`
- false: `n`, `0`, `no`, `false`, `falso`

`SetBooleanOptions` replaces those lists. Pass `null` to keep one of them:

```csharp
importer.SetBooleanOptions(
    trueStrings: new[] { "x", "ok", "true" },
    falseStrings: new[] { "", "-", "false" });   // "" will not match: an empty cell is always "empty"

importer.SetBooleanOptions(trueStrings: new[] { "remote" }); // only changes the "true" list
```

### Errors and the error strategy

`Import()` returns an `ImportResult<T>`:

| Member | Description |
|---|---|
| `ImportedItems` | The imported objects, in the order of the rows |
| `Errors` | A list of `ImportErrorInfo` |
| `Result` | `Ok` (no errors), `PartialOk` (errors and at least one imported item) or `Error` (errors and no items) |

Each `ImportErrorInfo` has:

| Property | Description |
|---|---|
| `ErrorType` | `InvalidValue`, `ColumnNotFound`, `DuplicatedColumn` or `SheetEmpty` |
| `Row`, `Column` | 1-based position of the cell (`0` for `ColumnNotFound`) |
| `ColumnName` | The column **letter** (`"C"`); for `ColumnNotFound`, the header text you mapped |
| `CellValue` | The text of the cell |

`SetErrorStrategy` decides what happens with a row that has an invalid cell:

```csharp
// Default: the row is not added to ImportedItems
importer.SetErrorStrategy(ErrorStrategy.DoNotAddElement);

// The row is added; the invalid properties keep their default value
importer.SetErrorStrategy(ErrorStrategy.AddElement);
```

In both cases the error is in `Errors`.

Rows where every cell under the header is empty are skipped: they do not produce errors or items. If the sheet (or the header row) is empty, `Errors` contains a single `SheetEmpty` error.

### Duplicated columns

If the header has two columns with the same text (ignoring case, so `Name` and `NAME` are duplicates), `SetDuplicatedColumnsStrategy` chooses which one is used:

```csharp
importer.SetDuplicatedColumnsStrategy(DuplicatedColumnStrategy.TakeFirst);  // default
importer.SetDuplicatedColumnsStrategy(DuplicatedColumnStrategy.TakeLast);
importer.SetDuplicatedColumnsStrategy(DuplicatedColumnStrategy.RaiseError); // nothing is imported
```

With every strategy a `DuplicatedColumn` error is added, so the result is `PartialOk` (or `Error` with `RaiseError`) even if all the rows were imported.

### Nested objects

You can fill properties of an object inside your class (1-to-1). The nested object must already exist, so create it in the constructor or in the property initializer:

```csharp
public class Order
{
    public string Number { get; set; }
    public Address ShippingAddress { get; set; } = new Address();
}

public class Address
{
    public string City { get; set; }
    public string Country { get; set; }
}

var importer = new Importer<Order>()
    .For(o => o.Number, "Order")
    .For(o => o.ShippingAddress.City, "City")
    .For(o => o.ShippingAddress.Country, "Country");
```

### Row number

`SetRowIndex` stores the Excel row number of each item in an `int` property. It is useful to show messages such as "row 7: ...":

```csharp
public class Customer
{
    public int Row { get; set; }
    // ...
}

importer.SetRowIndex(c => c.Row); // with the header in row 1, the first item has Row = 2
```

### Custom logic per row (`CustomFor`)

`CustomFor` runs an action for every data row, after the `For` mappings. It receives a `Dictionary<string, string>` with **all** the columns of the header (mapped or not), with the header text as the key and the cell text as the value, and the object being filled:

```csharp
importer
    .For(c => c.Name, "Name")
    .CustomFor((row, customer) =>
    {
        // Columns that are not mapped with For are also available
        customer.Name = $"{row["Name"]} {row["Surname"]}".Trim();
    });
```

- The keys are the header texts and ignore case (`row["surname"]` works). Columns with an empty header are not included. Use `TryGetValue` if a column may be missing.
- Values are the cell text formatted by ClosedXML with the current culture: dates as `"15/03/2024 0:00:00"`, numbers as `"120,5"` (in a Spanish culture), booleans as `"TRUE"`/`"FALSE"`. Empty cells are `""`.
- With duplicated columns, the value follows the [duplicated columns strategy](#duplicated-columns).
- You can call `CustomFor` several times; the actions run in order.

### Generating the Excel template

`GenerateExcel` creates an `.xlsx` with a sheet named after your class and a header row (bold, with a border and frozen) with the column names of the mapping, in the same order as the `For` calls:

```csharp
var importer = new Importer<Customer>()
    .For(c => c.Name, "Name")
    .For(c => c.Email, "Email")
    .For(c => c.Balance, "Balance");

using (var template = importer.GenerateExcel())
using (var file = File.Create("customers-template.xlsx"))
{
    template.CopyTo(file);
}
```

Pass a list to add sample rows below the header:

```csharp
var samples = new List<Customer>
{
    new Customer { Name = "Ana", Email = "ana@example.com", Balance = 120.5m }
};

using (var template = importer.GenerateExcel(samples))
using (var file = File.Create("customers-sample.xlsx"))
{
    template.CopyTo(file);
}
```

The returned stream is a `MemoryStream` positioned at the beginning, ready to be copied or returned from a web endpoint. A file generated this way can be imported back with the same importer.

## Options reference

| Method | Default | Description |
|---|---|---|
| `FromExcel(Stream)` | — (required) | The `.xlsx` to import; reads the first sheet |
| `FromExcel(Stream, int sheetIndex)` | `1` | Sheet by 1-based position |
| `FromExcel(Stream, string sheetName)` | — | Sheet by name (ignores case) |
| `For(p => p.Prop, "Header")` | — | Maps a header to a property (header matching ignores case). Throws `ArgumentException` if the expression is not a writable property |
| `SetInitialCoordinates(headerStartColumn, headerStartRow)` | `1`, `1` | Position of the first header cell; data starts in the next row |
| `SetErrorStrategy(ErrorStrategy)` | `DoNotAddElement` | Discard (`DoNotAddElement`) or keep (`AddElement`) rows with invalid cells |
| `SetDuplicatedColumnsStrategy(DuplicatedColumnStrategy)` | `TakeFirst` | `TakeFirst`, `TakeLast` or `RaiseError` |
| `SetBooleanOptions(trueStrings, falseStrings)` | See [Boolean values](#boolean-values) | Replaces the texts accepted as `true`/`false` |
| `SetRowIndex(p => p.IntProp)` | — | Stores the Excel row number in the property |
| `CustomFor((row, item) => ...)` | — | Runs custom code for every row |
| `Import()` | — | Reads the sheet and returns an `ImportResult<T>` |
| `GenerateExcel()` / `GenerateExcel(List<T>)` | — | Returns a template `.xlsx` (optionally with sample rows) |

## Complete example

An HR application imports employees from a file whose first two rows contain a title. Some data needs custom handling: a nested address, a list of skills in a single cell, `remote`/`office` instead of yes/no, and messages for the user that point to the cell.

|   | A    | B              | C          | D        | E      | F         | G       | H                 |
|---|------|----------------|------------|----------|--------|-----------|---------|-------------------|
| 1 | Employees 2024 |  |            |          |        |           |         |                   |
| 2 |      |                |            |          |        |           |         |                   |
| 3 | Code | Full name      | Hire date  | Salary   | Mode   | City      | Country | Skills            |
| 4 | E001 | Ana García     | 2021-03-01 | 42000    | remote | Madrid    | Spain   | C#, SQL           |
| 5 | E002 | Luis Pérez     | 2022-11-15 |          | office | Sevilla   | Spain   | Excel             |
| 6 | E003 | Marta Ruiz     | not a date | 39000    | office | Valencia  | Spain   |                   |

```csharp
public class Employee
{
    public int Row { get; set; }
    public string Code { get; set; }
    public string FullName { get; set; }
    public DateTime HireDate { get; set; }
    public decimal? Salary { get; set; }
    public bool Remote { get; set; }
    public Address Address { get; set; } = new Address();
    public List<string> Skills { get; set; } = new List<string>();
}

public class Address
{
    public string City { get; set; }
    public string Country { get; set; }
}

public static class EmployeeImport
{
    public static Importer<Employee> CreateImporter() => new Importer<Employee>()
        .SetInitialCoordinates(headerStartColumn: 1, headerStartRow: 3)
        .SetErrorStrategy(ErrorStrategy.DoNotAddElement)
        .SetDuplicatedColumnsStrategy(DuplicatedColumnStrategy.RaiseError)
        .SetBooleanOptions(trueStrings: new[] { "remote" }, falseStrings: new[] { "office" })
        .SetRowIndex(e => e.Row)
        .For(e => e.Code, "Code")
        .For(e => e.FullName, "Full name")
        .For(e => e.HireDate, "Hire date")
        .For(e => e.Salary, "Salary")
        .For(e => e.Remote, "Mode")
        .For(e => e.Address.City, "City")
        .For(e => e.Address.Country, "Country")
        .CustomFor((row, employee) =>
        {
            // List<string> is not a supported type, so it is filled by hand
            if (row.TryGetValue("Skills", out var skills) && !string.IsNullOrWhiteSpace(skills))
            {
                employee.Skills = skills.Split(',').Select(s => s.Trim()).ToList();
            }
        });

    public static (List<Employee> Employees, List<string> Messages) Import(Stream excel)
    {
        var result = CreateImporter()
            .FromExcel(excel, "Employees")
            .Import();

        var messages = result.Errors.Select(e =>
        {
            switch (e.ErrorType)
            {
                case ImportErrorType.ColumnNotFound: return $"Missing column '{e.ColumnName}'";
                case ImportErrorType.DuplicatedColumn: return $"The column '{e.CellValue}' appears more than once (cell {e.ColumnName}{e.Row})";
                case ImportErrorType.InvalidValue: return $"Invalid value '{e.CellValue}' in cell {e.ColumnName}{e.Row}";
                default: return "The sheet is empty";
            }
        }).ToList();

        return (result.ImportedItems, messages);
    }
}
```

```csharp
using (var stream = File.OpenRead("employees.xlsx"))
{
    var (employees, messages) = EmployeeImport.Import(stream);

    foreach (var employee in employees)
    {
        Console.WriteLine($"Row {employee.Row}: {employee.FullName}, {employee.Address.City}, remote: {employee.Remote}, skills: {string.Join("/", employee.Skills)}");
    }

    messages.ForEach(Console.WriteLine);
}
```

Output:

```text
Row 4: Ana García, Madrid, remote: True, skills: C#/SQL
Row 5: Luis Pérez, Sevilla, remote: False, skills: Excel
Invalid value 'not a date' in cell C6
```

Marta's row is not imported because its hire date is invalid (`DoNotAddElement`), and the message tells the user which cell to fix.

## Common errors and pitfalls

| Symptom | Cause and solution |
|---|---|
| `ExcelImportException: No excel stream provided` | `Import()` was called without `FromExcel(...)`. |
| `PropertyTypeNotSupportedException` (a `NotImplementedException`) | A mapped property is not `int`, `decimal`, `float`, `DateTime`, `bool` (or nullable) or `string`. Fill it in `CustomFor`. It is only thrown when there is at least one data row. |
| `ArgumentException` in `For(...)` | The expression is not a property with a setter (a method call such as `p => p.Name.Trim()`, a field, or `public string Code => ...`), or the column name is empty. |
| `ArgumentException: There isn't a worksheet named ...` / `... associated with that position` | The sheet name or index passed to `FromExcel` does not exist. |
| `SheetEmpty` error | The sheet has no data, or the header row (row 1, or the one set with `SetInitialCoordinates`) is empty. Check the sheet and the header position. |
| `TargetException: Non-static method requires a target` | A nested object (`p => p.Address.City`) is `null`. Create it in the constructor or in the property initializer. |
| `ColumnNotFound` error and default values | The header text in `For` does not match the Excel (check spaces, accents and typos; case is ignored). |
| `PartialOk` although all rows were imported | There are `DuplicatedColumn` or `ColumnNotFound` errors: they do not discard rows but they are errors. |
| Numbers or dates as text are rejected (or parsed wrongly) | Text cells are parsed with `CultureInfo.CurrentCulture` (`"1,5"` vs `"1.5"`, `dd/MM` vs `MM/dd`). Set the culture of the thread before importing, or ask for real number/date cells. |
| `InvalidValue` with an empty `CellValue` | An empty cell in a non-nullable `int`, `decimal`, `float`, `DateTime` or `bool` property. Use the nullable type if the value is optional. |
| `KeyNotFoundException` in `CustomFor` | That column is not in the header. Use `TryGetValue`. |
| Wrong results when importing in parallel | The importer is not thread-safe. Create one per import (for example with a factory method, as in the ASP.NET Core example). |
| Empty file when returning `GenerateExcel()` in versions up to 2.3 | Those versions returned the stream positioned at the end. Set `stream.Position = 0` or update to 3.0+. |

## Upgrading from 2.x

Version 3.0 has no API changes (the public methods and types are the same, plus `SetInitialCoordinates` and two exceptions that are now public), but some behaviours changed. Review them if you are upgrading:

| Situation | 2.x | 3.0 |
|---|---|---|
| Empty sheet or empty header row | `NullReferenceException` | `SheetEmpty` error in `Errors` |
| Importing twice with the same importer | The second import could read the columns of the first file and did not report `ColumnNotFound` | Each `Import()` analyses the header again |
| Empty header cells between columns | Reported as `DuplicatedColumn` errors (and nothing imported with `RaiseError`) | Ignored |
| Header texts that differ only in case (`Name` / `NAME`) | Not detected as duplicated | `DuplicatedColumn`, and the strategy applies |
| `CustomFor` dictionary keys | Case-sensitive, with a `""` key for empty headers | Ignore case, no empty keys |
| Header and boolean comparisons | Culture-aware (failed with some cultures, such as Turkish) | Ordinal, ignoring case |
| `For(...)` with something that is not a writable property | `NullReferenceException` or `ArgumentException` when importing, or silently ignored (fields) | `ArgumentException` when calling `For` |
| `For(...)` with an empty column name | `ColumnNotFound` error | `ArgumentException` |
| Blank rows inside the data | Processed: `InvalidValue` errors, or empty items with `AddElement` | Skipped |
| Unsupported property type | `NotImplementedException` | `PropertyTypeNotSupportedException` (inherits from `NotImplementedException`) |
| `GenerateExcel()` stream | Positioned at the end | Positioned at the beginning |
| `GenerateExcel(samples)` with nested properties | `TargetException` | Works |

## Need help?

Do you need to integrate Excel imports or other .NET developments into your application? At [IntNovAction](https://www.intnovaction.com) we can help.

## Contributing

Issues and pull requests are welcome at [GitHub](https://github.com/intnovaction/IntNovAction.Utils.ExcelImporter).

1. Fork the repository and create a branch.
2. Build and run the tests (the test project needs the .NET 10 SDK): `dotnet test`.
3. Add tests for your change and open a pull request against `master`.

## License

[MIT](https://github.com/intnovaction/IntNovAction.Utils.ExcelImporter/blob/master/LICENSE.txt) © IntNovAction
