# Changelog

## Unreleased

### Fixed

- Draw and Impress sizes given as strings without a unit, such as `"2"`, use the document unit instead of making the shape disappear
- `setCellVerticalAlign()` accepts `"center"`, which used to put the text at the bottom of the cell
- `bold`, `italic`, and `underline` set to `False` in a Writer run turn off the formatting of its paragraph
- SVG images that start with a byte order mark, a comment, or a doctype are recognized
- A Writer table row that is rejected is no longer partly added to the table
- `getPoints()` reads shapes from programs that separate view box values with commas
- `None` is written as blank text instead of the word "None"
- Files follow the OpenDocument 1.3 schema more closely: the order of Calc cell style properties, quoted text in date formats, connector view boxes, slide title and content styles, and Writer tables without rows
- `openDocument()` reads more of what other programs write: images in the `media/` folder that Microsoft Office uses, image links that start with `./`, shapes with hyperlinks, and files without a `mimetype`
- `openDocument()` reports slide tables and charts as `"table"` and `"object"` instead of `"image"`, and works out the position of shapes that are moved before they are rotated
- `openDocument()` reads the position and rotation of rotated shapes that LibreOffice saved with a tiny rounding error
- `getText()` leaves out earlier cell values from Calc change tracking and pronunciation guides
- Writer tables and runs accept generators, such as `table.addRow(map(str, values))`, which used to give empty rows
- Colors may be written as `"#f00"` or `"ff0000"`, which used to be shown as black
- Calc sheet names that spreadsheet programs do not accept are adjusted in the file, such as `a/b` to `a_b`, instead of being replaced completely
- Exporting a Writer document that ends with a page break no longer affects content added afterwards
- Tabs in Calc cells are no longer dropped by LibreOffice, which joined the words around them
- Calc number and date formats work on cells with a named style, such as "Good"
- Draw and Impress accept `Decimal`, `Fraction`, and numpy numbers for sizes and rotation
- Writer table columns have the widths they were given; LibreOffice showed some of them too narrow or too wide
- Text without a font size in Draw and Impress is the same size in other programs as in LibreOffice
- Line breaks in Calc cells are shown by Excel
- `getBounds()` works on lines, polylines, and connectors

### Changed

- Calc rows and columns below 1 raise `ValueError` (they used to be left out of the file without a warning)
- Draw and Impress sizes that are not lengths, such as `"wide"`, raise `ValueError`
- Colors that are not hex values, such as `"red"`, raise `ValueError` (they used to be shown as black)
- Connectors between shapes on different pages or slides raise `ValueError`, since they can not be stored in the file
- Damaged images, and images with no width or height, raise `ValueError` with a clear message

## 1.1.2 - 2027-01-01

### Fixed

- Calc rows grow to fit large fonts and several lines of text, unless a row height is set
- Line breaks in Calc cells are shown instead of running the lines together
- Numbers work as sizes in Calc and Writer: inches for widths, heights, indents, and spacing, and points for fonts
- An error while exporting no longer damages a file that already exists
- Automatic sheet, page, and slide names skip names already in use
- `openDocument()` no longer returns the text of Writer text boxes twice, or includes comments, deleted text, and image descriptions
- Calc document settings are named, as the file format requires

## 1.1.1 - 2027-01-01

### Added

- Calc number, currency, percent, and date formats: `setCellNumberFormat()`, `setCellCurrencyFormat()`, `setCellPercentFormat()`, `setCellDateFormat()`, and `clearCellFormat()`
- Writer images: `addImage()` for PNG, JPEG, GIF, BMP, and SVG
- Writer page setup: `setPageSize()`, `setPageOrientation()`, `setPageMargins()`, and `getPageSize()`

### Fixed

- Column widths and row heights set past the last used cell are no longer lost
- The Calc "Heading 1" and "Heading 2" styles have their intended sizes, 18pt and 12pt
- Calc calculation settings are written to the file, so wildcards such as `"ap*"` work in formulas

### Changed

- Calc dates without a time are shown as `YYYY-MM-DD` instead of with a time of midnight

## 1.1.0 - 2027-01-01

ooolib-python now creates Writer, Impress, and Draw documents as well as Calc spreadsheets, and can read information from existing ODF files.

### Added

- **Writer** text documents (ODT): headings, paragraphs, mixed formatting, bulleted and numbered lists, tables, font selection, and page breaks
- **Impress** presentations (ODP): slides, slide layouts, page size, backgrounds, and every Draw shape
- **Draw** drawings (ODG): rectangles, ellipses, polygons, lines, arrows, dashes, text boxes, rotation, groups, connectors that stay attached to shapes, and PNG, JPEG, GIF, BMP, and SVG images
- `ooolib.openDocument()` reads metadata, text, pages, shapes, connections, and images from ODF files
- Numeric coordinates with a choice of units in Draw and Impress
- Automated tests, including checks with LibreOffice when it is installed

### Fixed

- Special characters in text, names, metadata, and formulas are escaped
- Tabs, line breaks, and repeated spaces in text are kept
- Characters that XML does not allow are removed instead of producing a file that will not open
- Formatting on empty Calc cells is no longer lost
- Exporting large spreadsheets is much faster

### Changed

- `setCellFloat()` raises `ValueError` for values that are not finite numbers (they used to be shown as 0), and stores `True` and `False` as 1 and 0

## 1.0.0 - 2022-12-29

Complete rewrite for Python 3, creating Calc spreadsheets (ODS).
