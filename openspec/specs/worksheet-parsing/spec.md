# worksheet-parsing Specification

## Purpose

Defines how xlsxReader turns an `.xlsx` package into an in-memory table: enumerating
worksheets, resolving the selected worksheet to its package part, and returning a
header-first array-of-arrays table that never carries fully-empty rows or columns.

## Requirements

### Requirement: Worksheet name enumeration
The library SHALL list the worksheet names declared in the package workbook in
workbook order for the selected file.

#### Scenario: Names in workbook order
- **WHEN** `getWorksheetNames` is called on a package whose workbook declares multiple sheets
- **THEN** the returned array lists the sheet names in the order the workbook declares them

#### Scenario: Missing workbook metadata
- **WHEN** `getWorksheetNames` is called on data without `xl/workbook.xml`
- **THEN** it SHALL reject with an error

### Requirement: Worksheet part resolution via relationships
`readWorksheetByName` SHALL resolve the named sheet's package part through the
workbook relationships (`sheet r:id` -> `xl/_rels/workbook.xml.rels` -> target,
normalised), falling back to the legacy `xl/worksheets/sheet<sheetId>.xml` name only
when the relationships part is missing or cannot resolve the id; SHALL throw when
neither attempt finds a part.

#### Scenario: Sheet id and package file name disagree
- **WHEN** a sheet declares `sheetId=2` but its relationship target points to `sheet1.xml`
- **THEN** the data of `sheet1.xml` is returned under that sheet name

#### Scenario: Package without relationships part
- **WHEN** the package has no `xl/_rels/workbook.xml.rels`
- **THEN** the part is resolved by the legacy `sheet<sheetId>.xml` name

#### Scenario: Unknown sheet name
- **WHEN** `readWorksheetByName` is called with a name the workbook does not declare
- **THEN** it SHALL reject with an error

### Requirement: Header-first table output for a resolved sheet
For a resolved worksheet, `readWorksheetByName` SHALL return an array of rows where
row 0 holds the first non-empty row of the sheet (the header) and each subsequent
row holds that row's cell values in column order; values come from shared strings
(`t="s"`), inline strings (`t="inlineStr"`), or the raw text content of the value
element, and cells absent from the sheet XML are `null`.

#### Scenario: Standard sheet
- **WHEN** a worksheet with a value-bearing first row and data rows is read
- **THEN** row 0 holds the first row's values and each data row follows in order with nulls for absent cells

### Requirement: Empty-cell and empty-row/column definition
A cell value SHALL be considered empty when it is `null`, the empty string, or a
whitespace-only string; a row or a column SHALL be considered empty when every one
of its cells in the returned table is empty, and non-empty otherwise.

#### Scenario: Whitespace-only cell
- **WHEN** a cell's parsed value is a whitespace-only string
- **THEN** it is treated as an empty cell for row and column decisions

#### Scenario: Numeric-looking and zero values
- **WHEN** a cell carries a numeric-looking string such as `"0"`
- **THEN** it is a non-empty value and keeps its row/column in the table

### Requirement: No fully-empty rows in returned tables
`readWorksheetByName` SHALL NOT return any row in which every cell is empty, and
SHALL use the first non-empty row of the sheet as the header row.

#### Scenario: Trailing styled empty rows
- **WHEN** the sheet XML ends with `<row>` elements that carry no value-bearing cells
- **THEN** the returned table ends at the last row with at least one non-empty cell

#### Scenario: Interleaved empty rows
- **WHEN** rows with only empty cells appear between data rows
- **THEN** the returned table compacts them out while preserving the order of the non-empty rows

#### Scenario: Empty first row
- **WHEN** the first row element(s) of the sheet carry only empty cells
- **THEN** the first non-empty row becomes row 0 of the returned table

### Requirement: No fully-empty columns in returned tables
`readWorksheetByName` SHALL NOT return any column in which every cell across the
returned rows (header included) is empty.

#### Scenario: Styled header cells beyond data
- **WHEN** the header row carries valueless cells beyond the columns that ever hold data
- **THEN** those columns do not appear in the returned table

#### Scenario: Empty header with data below
- **WHEN** a column's header cell is empty but any data cell in that column is non-empty
- **THEN** the column is kept, with `null` as its header entry

### Requirement: Column span follows non-empty cells, not header width
The number of columns of the returned table SHALL cover every column that holds at
least one non-empty cell anywhere in the sheet, and data cells beyond the header
row's cell count SHALL not be dropped.

#### Scenario: Data wider than header
- **WHEN** the header row holds fewer non-empty cells than some data row
- **THEN** the table has as many columns as the widest non-empty extent, with the header row padded with `null`

#### Scenario: Entirely empty sheet
- **WHEN** the resolved worksheet carries no non-empty cell at all
- **THEN** `readWorksheetByName` returns an empty array (no rows, no placeholder padding)
