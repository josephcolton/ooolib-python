#################################################################################
# ooolib-python - Python module for creating Open Document Format documents.    #
# Copyright (C) 2006-2026  Joseph Colton                                        #
#                                                                               #
# You can contact me by email at josephcolton@gmail.com                         #
#################################################################################
"""Tests that apply to every document type, plus Calc, Writer, and Impress."""

# Import python modules
import datetime
import decimal
import io
import re
import unittest
import zipfile

# Import test helpers (also puts code/ on the path)
import helpers
import ooolib

DOCUMENT_TYPES = [
    (ooolib.Calc, ".ods", "spreadsheet"),
    (ooolib.Writer, ".odt", "text"),
    (ooolib.Impress, ".odp", "presentation"),
    (ooolib.Draw, ".odg", "graphics"),
]

class AllDocumentsTest(helpers.DocumentTestCase):
    def test_blank_documents_are_valid(self):
        for documentClass, extension, documentType in DOCUMENT_TYPES:
            with self.subTest(documentType):
                filename = self.export(documentClass(), "blank" + extension)
                self.assertEqual(ooolib.openDocument(filename).type, documentType)

    def test_export_twice_gives_same_content(self):
        for documentClass, extension, documentType in DOCUMENT_TYPES:
            with self.subTest(documentType):
                doc = documentClass()
                first = self.export(doc, "first" + extension)
                second = self.export(doc, "second" + extension)
                self.assertEqual(self.readZipString(first, "content.xml"),
                                 self.readZipString(second, "content.xml"))

    def test_export_to_file_object(self):
        output = io.BytesIO()
        ooolib.Writer().export(output)
        with zipfile.ZipFile(output) as archive:
            self.assertEqual(archive.namelist()[0], "mimetype")

    def test_failed_export_keeps_existing_file(self):
        doc = ooolib.Draw()
        filename = self.export(doc, "keep.odg")
        doc.content.activePage.addRectangle(1, 1, 1, 1).data["width"] = "wide"
        doc.content.activePage.getShapes()[0].setRotation(10)
        self.assertRaises(ValueError, doc.export, filename)
        self.assertValidODF(filename)

    def test_colors_are_checked(self):
        calc, writer, impress, draw = ooolib.Calc(), ooolib.Writer(), ooolib.Impress(), ooolib.Draw()
        table, slide, page = calc.content.activeTable, impress.content.activeSlide, draw.content.activePage
        writerTable = writer.content.addTable(columns=1)
        for call in (lambda color: table.setCellFontColor(1, 1, color),
                     lambda color: table.setCellBackgroundColor(1, 1, color),
                     lambda color: writer.content.addParagraph("x", fontcolor=color),
                     lambda color: writer.content.addParagraph([("x", {"fontcolor": color})]),
                     lambda color: writerTable.addRow(["x"], background=color),
                     lambda color: slide.addContent("x", fontcolor=color),
                     lambda color: slide.setBackgroundColor(color),
                     lambda color: page.addRectangle(1, 1, 1, 1, fillcolor=color),
                     lambda color: page.addLine(1, 1, 2, 2, strokecolor=color),
                     lambda color: page.addTextBox(1, 1, 1, 1, "x", fontcolor=color)):
            self.assertRaises(ValueError, call, "red")
            call("#a1b")
        table.setCellText(1, 1, "x")
        for doc, count in ((calc, 2), (writer, 3), (impress, 2), (draw, 3)):
            content = doc.content.toString()
            self.assertNotIn("red", re.findall('color="([^"]*)"', content))
            self.assertEqual(content.count('"#aa11bb"'), count)

    def test_automatic_names_are_unique(self):
        calc, draw, impress = ooolib.Calc(), ooolib.Draw(), ooolib.Impress()
        calc.content.addTable("Sheet2")
        draw.content.addPage("page2")
        impress.content.addSlide("Slide2")
        self.assertEqual(calc.content.addTable().getTableName(), "Sheet3")
        self.assertEqual(draw.content.addPage().getPageName(), "page3")
        self.assertEqual(impress.content.addSlide().getSlideName(), "Slide3")

    def test_none_is_blank(self):
        calc, writer, impress, draw = ooolib.Calc(), ooolib.Writer(), ooolib.Impress(), ooolib.Draw()
        calc.content.activeTable.setCellText(1, 1, None)
        writer.content.addHeading(None)
        writer.content.addParagraph(None)
        writer.content.addParagraph([None, (None, {"bold": True})])
        impress.content.activeSlide.setTitle(None)
        impress.content.activeSlide.addContent(None)
        draw.content.activePage.addTextBox(1, 1, 1, 1, None)
        for doc in (calc, writer, impress, draw):
            doc.meta.setTitle(None)
            doc.meta.addKeyword(None)
            filename = self.export(doc, "none.odf")
            self.assertNotIn("None", self.readZipString(filename, "content.xml"))
            info = ooolib.openDocument(filename)
            self.assertEqual((info.meta["title"], info.meta["keywords"]), (None, []))

    def test_metadata_with_special_characters(self):
        for documentClass, extension, documentType in DOCUMENT_TYPES:
            with self.subTest(documentType):
                doc = documentClass()
                doc.meta.setTitle('A & B <"x">')
                doc.meta.setSubject("Subject & more")
                doc.meta.setDescription("Line <1>")
                doc.meta.addKeyword("R&D")
                doc.meta.addKeyword("R&D") # Duplicate keywords are ignored
                filename = self.export(doc, "meta" + extension)
                meta = ooolib.openDocument(filename).meta
                self.assertEqual(meta["title"], 'A & B <"x">')
                self.assertEqual(meta["subject"], "Subject & more")
                self.assertEqual(meta["description"], "Line <1>")
                self.assertEqual(meta["keywords"], ["R&D"])


class CalcTest(helpers.DocumentTestCase):
    def setUp(self):
        helpers.DocumentTestCase.setUp(self)
        self.doc = ooolib.Calc()
        self.table = self.doc.content.activeTable

    def test_column_ids(self):
        expected = {1: "A", 25: "Y", 26: "Z", 27: "AA", 52: "AZ", 53: "BA", 702: "ZZ", 703: "AAA", 16384: "XFD"}
        for col in expected:
            self.assertEqual(self.table.convertCellRowCol2Id(7, col), expected[col] + "7")

    def test_column_ids_round_trip(self):
        for col in range(1, 3000):
            cellId = self.table.convertCellRowCol2Id(12, col)
            self.assertEqual(self.table.convertCellId2RowCol(cellId), (12, col))

    def test_cell_text(self):
        self.table.setCellText(1, 1, "a\tb")
        self.table.setCellText(2, 1, "  two  spaces")
        self.table.setCellText(3, 1, "Tom & <Jerry>")
        filename = self.export(self.doc, "text.ods")
        self.assertEqual(ooolib.openDocument(filename).getText(), "a\tb\n  two  spaces\nTom & <Jerry>")

    def test_lines_in_cells_are_paragraphs(self):
        self.table.setCellText(1, 1, "one\ntwo & <three>")
        filename = self.export(self.doc, "lines.ods")
        self.assertIn("<text:p>one</text:p><text:p>two &amp; &lt;three&gt;</text:p>",
                      self.readZipString(filename, "content.xml"))
        self.assertEqual(ooolib.openDocument(filename).getText(), "one\ntwo & <three>")

    def test_cells_with_lines_wrap(self):
        self.table.setCellText(1, 1, "one\ntwo")
        self.table.setCellText(2, 1, "one\ntwo")
        self.table.setCellBold(2, 1)
        self.table.setCellText(3, 1, "one\ntwo")
        self.table.setCellStyle(3, 1, "Good")
        self.table.setCellText(4, 1, "one")
        content = self.exportContent("wrap.ods")
        cells = re.findall(r"<table:table-cell ([^>]*)>", content)
        for cell in cells[:3]:
            style = re.search(r'table:style-name="(\w+)"', cell).group(1)
            self.assertRegex(content, r'<style:style style:name="%s"[^>]*><style:table-cell-properties '
                                      r'fo:wrap-option="wrap"/>' % style)
        self.assertRegex(content, r'style:parent-style-name="Good"><style:table-cell-properties fo:wrap-option')
        self.assertNotIn("table:style-name", cells[3])

    def test_only_rows_with_a_height_are_fixed(self):
        self.table.setCellText(1, 1, "x")
        self.table.setRowHeight(2, "1in")
        content = self.exportContent("rows.ods")
        self.assertIn('style:row-height="0.178in" fo:break-before="auto" style:use-optimal-row-height="true"', content)
        self.assertIn('style:row-height="1in" fo:break-before="auto" style:use-optimal-row-height="false"', content)

    def test_numbers_as_sizes(self):
        self.table.setColumnWidth(1, 2.5)
        self.table.setRowHeight(1, 1)
        self.table.setCellFontSize(1, 1, 14)
        self.table.setCellText(1, 1, "x")
        content = self.exportContent("sizes.ods")
        for attribute in ('style:column-width="2.5in"', 'style:row-height="1in"', 'fo:font-size="14pt"'):
            self.assertIn(attribute, content)

    def test_rows_and_columns_start_at_one(self):
        for row, col in ((0, 1), (1, 0), (-1, 1)):
            self.assertRaises(ValueError, self.table.setCellText, row, col, "x")
            self.assertRaises(ValueError, self.table.setCellBold, row, col)
        self.assertRaises(ValueError, self.table.setColumnWidth, 0, "1in")
        self.assertRaises(ValueError, self.table.setRowHeight, 0, "1in")

    def test_style_properties_are_in_order(self):
        self.table.setCellText(1, 1, "x")
        self.table.setCellBold(1, 1)
        self.table.setCellHorizontalAlign(1, 1, "center")
        self.table.setCellBackgroundColor(1, 1, "#ffff00")
        self.assertRegex(self.exportContent("order.ods"), r"<style:table-cell-properties [^>]*/>"
                                                          r"<style:paragraph-properties [^>]*/><style:text-properties ")

    def test_sheet_names_in_the_file(self):
        self.doc.content.addTable("sheet1")
        self.doc.content.addTable("2026/27 [draft]")
        self.doc.content.addTable("'quoted'")
        self.assertEqual(re.findall(r'<table:table table:name="([^"]*)"', self.exportContent("names.ods")),
                         ["Sheet1", "sheet1_2", "2026_27 _draft_", "_quoted_"])
        # Sheets are still found by the name they were given
        self.assertEqual(self.doc.content.setActiveTable("2026/27 [draft]").getTableName(), "2026/27 [draft]")

    def test_vertical_center(self):
        self.table.setCellText(1, 1, "x")
        self.table.setCellVerticalAlign(1, 1, "center")
        self.assertIn('style:vertical-align="middle"', self.exportContent("center.ods"))

    def test_style_names_are_encoded(self):
        self.table.setCellText(1, 1, "x")
        self.table.setCellStyle(1, 1, "Heading 1")
        self.assertIn('table:style-name="Heading_20_1"', self.exportContent("style.ods"))

    def test_dates(self):
        self.table.setCellDate(1, 1, datetime.date(2026, 1, 2))
        self.table.setCellDate(2, 1, datetime.datetime(2026, 1, 2, 3, 4, 5))
        filename = self.export(self.doc, "dates.ods")
        content = self.readZipString(filename, "content.xml")
        self.assertIn('office:date-value="2026-01-02"', content)
        self.assertIn('office:date-value="2026-01-02T03:04:05"', content)
        self.assertNotIn("Date Error", content)

    def test_control_characters(self):
        self.table.setTableName("Sheet\x00 One")
        self.table.setCellText(1, 1, "a\x0bb")
        filename = self.export(self.doc, "control.ods")
        self.assertEqual(ooolib.openDocument(filename).getText(), "ab")

    def test_float_values(self):
        values = [(5, "5"), (1.25, "1.25"), (decimal.Decimal("2.50"), "2.50"), ("42", "42"), (" 1.5 ", "1.5"),
                  (True, "1"), (False, "0")]
        for row, (value, expected) in enumerate(values, start=1):
            self.table.setCellFloat(row, 1, value)
        content = self.readZipString(self.export(self.doc, "floats.ods"), "content.xml")
        self.assertEqual(re.findall(r'office:value="([^"]*)"', content), [expected for (value, expected) in values])

    def test_invalid_floats(self):
        for value in ("abc", "", None, float("nan"), float("inf"), decimal.Decimal("NaN"), 10 ** 400):
            with self.subTest(str(value)[:10]):
                self.assertRaises(ValueError, self.table.setCellFloat, 1, 1, value)
        self.assertEqual(self.table.cellCount, 0)

    def test_empty_cells_keep_formatting(self):
        self.table.setCellText(1, 1, "x")
        self.table.setCellBackgroundColor(1, 3, "#ff0000") # Right of the data
        self.table.setCellStyle(4, 2, "Good")              # Below the data
        content = self.readZipString(self.export(self.doc, "empty.ods"), "content.xml")
        rows = re.findall(r"<table:table-row.*?</table:table-row>", content)
        self.assertEqual(len(rows), 4)
        styleName = re.search(r'<table:table-cell table:style-name="([^"]+)"/></table:table-row>', rows[0]).group(1)
        self.assertRegex(content, r'<style:style style:name="%s"[^>]*><style:table-cell-properties '
                                  r'fo:background-color="#ff0000"/>' % styleName)
        self.assertIn('<table:table-cell table:style-name="Good"/>', rows[3])

    def exportContent(self, filename):
        return self.readZipString(self.export(self.doc, filename), "content.xml")

    def test_number_formats(self):
        for row, value in ((1, 1234.5), (2, 0.25), (3, 9.99), (4, 1), (5, 2)):
            self.table.setCellFloat(row, 1, value)
        self.table.setCellNumberFormat(1, 1, decimals=1, thousands=True)
        self.table.setCellPercentFormat(2, 1, decimals=0)
        self.table.setCellCurrencyFormat(3, 1, "R&D", symbolAfter=True)
        self.table.setCellNumberFormat(4, 1, decimals=1, thousands=True) # Same as row 1
        self.table.setCellBold(4, 1)
        self.table.setCellPercentFormat(5, 1)
        self.table.clearCellFormat(5, 1)
        content = self.exportContent("numbers.ods")
        self.assertEqual(re.findall(r'office:value-type="(\w+)"', content),
                         ["float", "percentage", "currency", "float", "float"])
        number = ('number:decimal-places="%d" number:min-decimal-places="%d" number:min-integer-digits="1"')
        self.assertIn('<number:number %s number:grouping="true"/></number:number-style>' % (number % (1, 1)), content)
        self.assertIn('<number:number %s/><number:text>%%</number:text></number:percentage-style>' % (number % (0, 0)),
                      content)
        self.assertIn('<number:text> </number:text><number:currency-symbol>R&amp;D</number:currency-symbol>'
                      '</number:currency-style>', content)
        # Cells with the same format share a data style, and each one is defined once
        self.assertEqual(len(re.findall(r'style:data-style-name="N1"', content)), 2)
        self.assertEqual(len(re.findall(r'<number:number-style ', content)), 1)

    def test_date_formats(self):
        when = datetime.datetime(2026, 1, 2, 3, 4, 5)
        self.table.setCellDate(1, 1, when)
        self.table.setCellDateFormat(1, 1, 'MM/DD/YYYY HH:MM')
        self.table.setCellDate(2, 1, when)
        self.table.setCellDateFormat(2, 1, '"Month" mmmm')
        content = self.exportContent("dates.ods")
        styles = re.findall(r"<number:date-style.*?</number:date-style>", content)
        # MM is a month in a date and minutes in a time
        self.assertEqual(re.findall(r"<number:(\w+) ", styles[0]),
                         ["month", "day", "year", "hours", "minutes"])
        self.assertIn('<number:text>Month </number:text>'
                      '<number:month number:style="long" number:textual="true"/>', styles[1])

    def test_formats_with_named_styles(self):
        for row in (1, 2):
            self.table.setCellFloat(row, 1, 5)
            self.table.setCellStyle(row, 1, "Accent 1")
            self.table.setCellCurrencyFormat(row, 1)
        self.table.setCellDate(3, 1, datetime.date(2026, 1, 2))
        self.table.setCellStyle(3, 1, "Good")
        self.table.setCellText(4, 1, "x")
        self.table.setCellStyle(4, 1, "Good")
        content = self.exportContent("named.ods")
        styles = re.findall(r'<style:style style:name="(ce\d+)" style:family="table-cell" '
                            r'style:parent-style-name="(\w+)" style:data-style-name="N\d+"/>', content)
        self.assertEqual([parent for (name, parent) in styles], ["Accent_20_1", "Good"])
        self.assertEqual(re.findall(r'<table:table-cell table:style-name="(\w+)"', content),
                         [styles[0][0], styles[0][0], styles[1][0], "Good"])

    def test_dates_without_time_are_shown_without_time(self):
        self.table.setCellDate(1, 1, datetime.date(2026, 1, 2))
        self.table.setCellBold(1, 1)
        self.table.setCellDate(2, 1, datetime.datetime(2026, 1, 2, 3, 4))
        content = self.exportContent("plain.ods")
        self.assertRegex(content, r'style:data-style-name="N1"><style:text-properties fo:font-weight="bold"')
        self.assertEqual(content.count("<number:date-style"), 1)
        self.assertIn('<table:table-cell office:value-type="date" office:date-value="2026-01-02T03:04:00"', content)

    def test_invalid_formats(self):
        for pattern in ("", None, "YYY", "MMMMM", "Week D", "---", 'D "open'):
            with self.subTest(pattern):
                self.assertRaises(ValueError, self.table.setCellDateFormat, 1, 1, pattern)
        for decimals in (-1, 21, 1.5, "2", True):
            with self.subTest(decimals):
                self.assertRaises(ValueError, self.table.setCellNumberFormat, 1, 1, decimals)

    def test_column_and_row_sizes_past_the_data(self):
        self.table.setCellText(1, 1, "x")
        self.table.setColumnWidth(3, "2in")
        self.table.setRowHeight(4, "1in")
        content = self.exportContent("sizes.ods")
        columns = re.findall(r'<table:table-column table:style-name="(\w+)"', content)
        rows = re.findall(r'<table:table-row table:style-name="(\w+)"', content)
        self.assertEqual((len(columns), len(rows)), (3, 4))
        self.assertRegex(content, r'style:name="%s".{0,120}style:column-width="2in"' % columns[2])
        self.assertRegex(content, r'style:name="%s".{0,120}style:row-height="1in"' % rows[3])

    def test_heading_style_sizes(self):
        styles = self.readZipString(self.export(self.doc, "headings.ods"), "styles.xml")
        for name, size in (("Heading", "24pt"), ("Heading_20_1", "18pt"), ("Heading_20_2", "12pt")):
            style = re.search(r'<style:style style:name="%s".*?</style:style>' % name, styles).group(0)
            self.assertEqual(re.findall(r'fo:font-size="(\w+)"', style), [size])

    def test_calculation_settings_are_written_once(self):
        self.doc.content.addTable("Second")
        self.exportContent("first.ods")
        content = self.exportContent("second.ods")
        self.assertEqual(content.count("<table:calculation-settings "), 1)
        self.assertRegex(content, r'<office:spreadsheet><table:calculation-settings [^>]*'
                                  r'table:use-wildcards="true"/><table:table ')

    def test_formula_with_quotes(self):
        self.table.setCellFormulaCustom(1, 1, 'of:=IF(1>0;"yes";"no")')
        filename = self.export(self.doc, "formula.ods")
        self.assertIn('table:formula="of:=IF(1&gt;0;&quot;yes&quot;;&quot;no&quot;)"',
                      self.readZipString(filename, "content.xml"))


class WriterTest(helpers.DocumentTestCase):
    def test_text_round_trip(self):
        doc = ooolib.Writer()
        doc.content.addHeading("Title & More", level=1)
        doc.content.addParagraph("  indented   gap\tTab")
        doc.content.addParagraph("line one\nline two", bold=True)
        filename = self.export(doc, "writer.odt")
        self.assertEqual(ooolib.openDocument(filename).getText(),
                         "Title & More\n  indented   gap\tTab\nline one\nline two")

    def test_lists_round_trip(self):
        doc = ooolib.Writer()
        doc.content.addListItem("One", numbered=True)
        doc.content.addListItem("One a", level=2)
        doc.content.addListItem("Two", numbered=True)
        doc.content.addParagraph("After")
        doc.content.addListItem("Bullet")
        filename = self.export(doc, "lists.odt")
        self.assertEqual(ooolib.openDocument(filename).getText(), "One\nOne a\nTwo\nAfter\nBullet")
        content = self.readZipString(filename, "content.xml")
        # Two top level lists, the first with a nested list inside its first item
        self.assertEqual(content.count('<text:list text:style-name="'), 3)
        self.assertRegex(content, r'<text:list-item><text:p text:style-name="Standard">One</text:p>'
                                  r'<text:list text:style-name="L\d+"><text:list-item>'
                                  r'<text:p text:style-name="Standard">One a</text:p>')

    def test_sub_list_kind_does_not_change_earlier_sub_lists(self):
        doc = ooolib.Writer()
        doc.content.addListItem("One", numbered=True)
        doc.content.addListItem("Bullet note", level=2)
        doc.content.addListItem("Two", numbered=True)
        doc.content.addListItem("Sub-step", level=2, numbered=True)
        content = doc.content.toString()
        styles = re.findall(r'<text:list text:style-name="(L\d+)">', content)
        self.assertEqual(len(styles), 3)
        self.assertNotEqual(styles[1], styles[2])
        self.assertIn('<text:list-level-style-number text:level="1"', content)
        self.assertIn('<text:list-level-style-bullet text:level="2"', content)

    def test_deep_list_item_without_parent(self):
        doc = ooolib.Writer()
        doc.content.addListItem("Deep", level=3)
        filename = self.export(doc, "deep.odt")
        content = self.readZipString(filename, "content.xml")
        self.assertEqual(content.count("<text:list>") + content.count("<text:list "), 3)
        self.assertEqual(ooolib.openDocument(filename).getText(), "Deep")

    def test_mixed_runs_and_paragraph_layout(self):
        doc = ooolib.Writer()
        doc.content.addParagraph([("Rent:", {"bold": True}), " <$800> & ", ("due", {"bold": True})],
                                 align="center", indent="0.5in", spaceAfter="0.1in", keepWithNext=True)
        doc.content.addParagraph("Plain")
        filename = self.export(doc, "runs.odt")
        self.assertEqual(ooolib.openDocument(filename).getText(), "Rent: <$800> & due\nPlain")
        content = self.readZipString(filename, "content.xml")
        # Both bold runs share one text style
        self.assertEqual(content.count('style:family="text"'), 1)
        self.assertIn('<text:span text:style-name="T1">Rent:</text:span><text:s/>&lt;$800&gt; &amp;<text:s/>', content)
        for attribute in ('fo:text-align="center"', 'fo:margin-left="0.5in"',
                          'fo:margin-bottom="0.1in"', 'fo:keep-with-next="always"'):
            self.assertIn(attribute, content)
        self.assertIn('<text:p text:style-name="Standard">Plain</text:p>', content)

    def test_font_selection(self):
        doc = ooolib.Writer()
        doc.styles.setDefaultFont("DejaVu Sans", "11pt")
        doc.styles.setHeadingFont("DejaVu Serif")
        doc.content.addParagraph("Mono", fontname="Liberation Mono")
        doc.content.addParagraph(["Plain ", ("custom", {"fontname": "My Font"}), " text"])
        doc.content.addListItem("Item", fontname="Liberation Mono")
        doc.content.addHeading("Heading", level=2, fontname="Liberation Mono")
        doc.content.addHeading("Plain heading", level=3)
        filename = self.export(doc, "fonts.odt")
        self.assertEqual(ooolib.openDocument(filename).getText(),
                         "Mono\nPlain custom text\nItem\nHeading\nPlain heading")
        content = self.readZipString(filename, "content.xml")
        # Each font is declared once, and both paragraphs share one style
        self.assertEqual(content.count('<style:font-face style:name="Liberation Mono"'), 1)
        self.assertEqual(content.count('style:font-name="Liberation Mono"'), 2)
        # The heading style builds on its heading level; plain headings use the level directly
        self.assertRegex(content, r'<style:style style:name="(P\d+)" style:family="paragraph" '
                                  r'style:parent-style-name="Heading_20_2"><style:text-properties '
                                  r'style:font-name="Liberation Mono"/></style:style>')
        self.assertRegex(content, r'<text:h text:style-name="P\d+" text:outline-level="2">Heading</text:h>')
        self.assertIn('<text:h text:style-name="Heading_20_3" text:outline-level="3">Plain heading</text:h>', content)
        self.assertIn('<style:font-face style:name="My Font" svg:font-family="&apos;My Font&apos;"/>', content)
        self.assertIn('<style:text-properties style:font-name="My Font"/>', content)
        styles = self.readZipString(filename, "styles.xml")
        self.assertIn('<style:font-face style:name="DejaVu Sans"', styles)
        self.assertIn('style:font-name="DejaVu Sans" fo:font-size="11pt"', styles)
        self.assertIn('style:font-name="DejaVu Serif"', styles)

    def frameSizes(self, doc):
        return re.findall(r'<draw:frame [^>]*svg:width="([^"]+)" svg:height="([^"]+)"', doc.content.toString())

    def test_images(self):
        doc = ooolib.Writer()
        picture = helpers.makePNG(96, 48)
        doc.content.addImage(picture, name="A & B", align="center")
        doc.content.addImage(picture, width="2in")
        doc.content.addImage(picture, height=2)
        doc.content.addImage(helpers.SVG, width="1in", height="3in")
        filename = self.export(doc, "images.odt")
        self.export(doc, "images.odt") # Exporting again must not list the images twice
        self.assertEqual(self.frameSizes(doc), [("1in", "0.5in"), ("2in", "1in"), ("4in", "2in"), ("1in", "3in")])
        info = ooolib.openDocument(filename)
        # The repeated image is stored once
        self.assertEqual(sorted(image["mediaType"] for image in info.images), ["image/png", "image/svg+xml"])
        self.assertEqual(sorted(info.readImage(image["name"]) for image in info.images),
                         sorted([picture, helpers.SVG]))
        self.assertEqual(self.readZipString(filename, "META-INF/manifest.xml").count("Pictures/"), 2)
        content = self.readZipString(filename, "content.xml")
        self.assertIn('draw:name="A &amp; B"', content)
        self.assertIn('fo:text-align="center"', content)
        self.assertIn('meta:image-count="4"', self.readZipString(filename, "meta.xml"))

    def test_large_images_fit_the_page(self):
        doc = ooolib.Writer()
        doc.content.addImage(helpers.makePNG(1920, 960)) # 20in x 10in
        doc.content.addImage(helpers.makePNG(96, 1920))  # 1in x 20in
        doc.content.addImage(helpers.makePNG(96, 96), width="10in") # A chosen size is kept
        self.assertEqual(self.frameSizes(doc), [("6in", "3in"), ("0.45in", "9in"), ("10in", "10in")])
        # The page may also be set up after adding the images
        doc.styles.setPageSize("22in", "22in")
        doc.styles.setPageMargins("1in")
        self.assertEqual(self.frameSizes(doc), [("20in", "10in"), ("1in", "20in"), ("10in", "10in")])

    def test_invalid_images(self):
        doc = ooolib.Writer()
        self.assertRaises(ValueError, doc.content.addImage, b"not an image")
        self.assertRaises(OSError, doc.content.addImage, self.path("missing.png"))
        for size in (0, -1, "wide"):
            self.assertRaises(ValueError, doc.content.addImage, helpers.SVG, size)
        self.assertNotIn("<text:p", doc.content.toString())
        self.assertEqual(doc.content.pictureStore.getPictures(), [])

    def test_page_setup(self):
        doc = ooolib.Writer()
        self.assertEqual(doc.styles.getPageSize(), ("8.5in", "11in"))
        doc.styles.setPageSize("210mm", "297mm")
        doc.styles.setPageOrientation("landscape")
        doc.styles.setPageOrientation("landscape") # Already landscape, so nothing changes
        doc.styles.setPageMargins("20mm", left=0.5)
        doc.content.addTable([["A", "B"]])
        filename = self.export(doc, "page.odt")
        layout = ooolib.openDocument(filename).pageLayout
        self.assertEqual((layout["width"], layout["height"], layout["orientation"]), ("297mm", "210mm", "landscape"))
        styles = self.readZipString(filename, "styles.xml")
        for attribute in ('fo:margin-top="20mm"', 'fo:margin-right="20mm"', 'fo:margin-left="0.5in"'):
            self.assertIn(attribute, styles)
        # Tables fill the new space between the margins (297mm - 20mm - 0.5in)
        self.assertIn('style:width="10.4055in"', self.readZipString(filename, "content.xml"))

    def test_invalid_page_setup(self):
        doc = ooolib.Writer()
        self.assertRaises(ValueError, doc.styles.setPageSize, "wide", "11in")
        self.assertRaises(ValueError, doc.styles.setPageSize, 0, 11)
        self.assertRaises(ValueError, doc.styles.setPageSize, 8.5, 11, "sideways")
        self.assertRaises(ValueError, doc.styles.setPageOrientation, "sideways")
        self.assertRaises(ValueError, doc.styles.setPageMargins, "1in", left="-1in")
        self.assertEqual(doc.styles.getPageSize(), ("8.5in", "11in"))

    def test_numbers_as_sizes(self):
        doc = ooolib.Writer()
        doc.styles.setDefaultFont(fontsize=11)
        doc.content.addParagraph("x", fontsize=14, indent=0.5, spaceBefore=0.1, spaceAfter=0.2)
        doc.content.addTable([["A"]], padding=0.05)
        filename = self.export(doc, "sizes.odt")
        content = self.readZipString(filename, "content.xml")
        for attribute in ('fo:font-size="14pt"', 'fo:margin-left="0.5in"', 'fo:margin-top="0.1in"',
                          'fo:margin-bottom="0.2in"', 'fo:padding="0.05in"'):
            self.assertIn(attribute, content)
        self.assertIn('fo:font-size="11pt"', self.readZipString(filename, "styles.xml"))

    def test_runs_turn_formatting_off(self):
        doc = ooolib.Writer()
        doc.content.addParagraph(["a", ("b", {"bold": False}), ("c", {"italic": False, "underline": False})],
                                 bold=True, italic=True, underline=True)
        content = doc.content.toString()
        self.assertRegex(content, r'style:name="T1" style:family="text"><style:text-properties fo:font-weight="normal"')
        self.assertRegex(content, r'style:name="T2" style:family="text"><style:text-properties '
                                  r'fo:font-style="normal"[^>]*style:text-underline-style="none"/>')

    def test_tables_without_rows_are_left_out(self):
        doc = ooolib.Writer()
        table = doc.content.addTable(columns=2)
        self.assertNotIn("<table:table ", doc.content.toString())
        table.addRow(["a", "b"])
        self.assertIn("<table:table ", doc.content.toString())

    def test_generators(self):
        doc = ooolib.Writer()
        doc.content.addTable(map(str, [row, row + 1]) for row in (1, 3)).addRow(map(str, [5, 6]))
        doc.content.addParagraph(word for word in ("seven ", ("eight", {"bold": True})))
        self.assertEqual(ooolib.openDocument(self.export(doc, "generators.odt")).getText(),
                         "1\n2\n3\n4\n5\n6\nseven eight")

    def test_adding_content_after_exporting(self):
        doc = ooolib.Writer()
        doc.content.addListItem("One", numbered=True)
        doc.content.addPageBreak()
        first = self.export(doc, "first.odt")
        self.assertEqual(ooolib.openDocument(first).getText(), "One\n")
        self.assertEqual(ooolib.openDocument(first).meta["statistics"]["paragraph-count"], 2)
        doc.content.addListItem("Two", numbered=True)
        content = self.readZipString(self.export(doc, "second.odt"), "content.xml")
        self.assertEqual(content.count("<text:list "), 1)
        self.assertEqual(content.count("<text:p"), 2)

    def test_rejected_rows_are_not_added(self):
        doc = ooolib.Writer()
        table = doc.content.addTable(columns=2)
        self.assertRaises(ValueError, table.addRow, ["a", "b", "c"])
        self.assertRaises(TypeError, table.addRow, ["a", {"text": "b", "colour": "red"}])
        table.addRow(["Name", "Qty"], header=True) # Still allowed: there are no other rows
        self.assertEqual(doc.content.toString().count("<table:table-row"), 1)

    def test_reading_comments_notes_and_text_boxes(self):
        doc = ooolib.Writer()
        doc.content.addParagraph("MARK")
        original = self.export(doc, "original.odt")
        body = ('<text:tracked-changes><text:p>deleted</text:p></text:tracked-changes><text:p>A'
                '<office:annotation><text:p>comment</text:p></office:annotation>B'
                '<text:note><text:note-body><text:p>footnote</text:p></text:note-body></text:note>C'
                '<draw:frame><draw:text-box><text:p>box</text:p></draw:text-box><svg:desc>alt</svg:desc></draw:frame>'
                '</text:p>')
        filename = self.path("edited.odt")
        with zipfile.ZipFile(original) as source, zipfile.ZipFile(filename, "w") as target:
            for name in source.namelist():
                data = source.read(name).decode("UTF-8")
                target.writestr(name, data.replace('<text:p text:style-name="Standard">MARK</text:p>', body))
        self.assertEqual(ooolib.openDocument(filename).getText(), "ABC\nfootnote\nbox")

    def test_page_breaks(self):
        doc = ooolib.Writer()
        doc.content.addParagraph("Page one")
        doc.content.addPageBreak()
        doc.content.addHeading("Page two", level=2)
        doc.content.addListItem("Item one")
        doc.content.addPageBreak()
        doc.content.addListItem("Item two")
        doc.content.addPageBreak()
        doc.content.addTable([["Cell"]])
        doc.content.addPageBreak()
        filename = self.export(doc, "breaks.odt")
        self.assertEqual(ooolib.openDocument(filename).getText(), "Page one\nPage two\nItem one\nItem two\nCell\n")
        content = self.readZipString(filename, "content.xml")
        # One style for the heading, one shared by the list item and the trailing
        # empty paragraph, and one for the table
        self.assertEqual(content.count('fo:break-before="page"'), 3)
        self.assertEqual(len(re.findall(r'<text:(?:p|h) text:style-name="P\d+"', content)), 3)
        self.assertRegex(content, r'<style:style style:name="P\d+" style:family="paragraph" '
                                  r'style:parent-style-name="Heading_20_2"><style:paragraph-properties '
                                  r'fo:break-before="page"/>')
        self.assertRegex(content, r'<style:table-properties [^>]*fo:break-before="page"/>')
        self.assertIn('<text:p text:style-name="Standard">Page one</text:p>', content)
        # Both items stay in one list
        self.assertEqual(content.count("<text:list "), 1)
        # Only the next block gets the break, and the last break is only added once
        self.assertEqual(content.count("Item one</text:p>"), 1)
        self.assertEqual(doc.content.toString(), content)

    def test_table_round_trip(self):
        doc = ooolib.Writer()
        doc.content.addParagraph("Before")
        table = doc.content.addTable([["Name", "Qty"], ["A & B", "3"]], headerRows=1, bold=True)
        table.addRow([{"text": "Total", "colspan": 2, "align": "right"}])
        table.addRow(["Only one"])
        doc.content.addParagraph("After")
        filename = self.export(doc, "table.odt")
        self.assertEqual(ooolib.openDocument(filename).getText(),
                         "Before\nName\nQty\nA & B\n3\nTotal\nOnly one\n\nAfter")
        content = self.readZipString(filename, "content.xml")
        self.assertIn('xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"', content)
        self.assertEqual(content.count("<table:table-column "), 2)
        self.assertEqual(content.count("<table:table-row>"), 4)
        self.assertRegex(content, r"<table:table-header-rows><table:table-row>"
                                  r"(<table:table-cell [^>]*><text:p [^>]*>(Name|Qty)</text:p></table:table-cell>){2}"
                                  r"</table:table-row></table:table-header-rows>")
        self.assertIn('table:number-columns-spanned="2"><text:p', content)
        self.assertIn("<table:covered-table-cell/>", content)
        # Default width fills the page margins, split evenly
        self.assertIn('<style:table-properties style:width="6in" table:align="margins"/>', content)
        self.assertIn('style:column-width="3in"', content)
        # Shared borders are drawn once
        self.assertIn('fo:border="0.5pt solid #000000"', content)
        self.assertIn('fo:border-left="none" fo:border-right="0.5pt solid #000000" '
                      'fo:border-top="none" fo:border-bottom="0.5pt solid #000000"', content)
        meta = self.readZipString(filename, "meta.xml")
        self.assertIn('meta:table-count="1"', meta)

    def test_table_widths_and_cell_formatting(self):
        doc = ooolib.Writer()
        table = doc.content.addTable(columnWidths=["2in", 1], align="center", border=None, padding="0.1in")
        table.addRow([("Label:", {"italic": True}), {"text": "x", "background": "#dddddd", "valign": "middle"}])
        content = doc.content.toString()
        self.assertIn('<style:table-properties style:width="3in" table:align="center"/>', content)
        self.assertIn('style:column-width="2in"', content)
        self.assertIn('style:column-width="1in"', content)
        self.assertIn('fo:border="none" fo:padding="0.1in" fo:background-color="#dddddd" '
                      'style:vertical-align="middle"', content)
        self.assertRegex(content, r'<text:span text:style-name="T\d+">Label:</text:span>')

    def test_table_errors(self):
        doc = ooolib.Writer()
        with self.assertRaises(ValueError):
            doc.content.addTable()
        with self.assertRaises(ValueError):
            doc.content.addTable(columns=2, columnWidths=["1in"])
        table = doc.content.addTable(columns=2)
        with self.assertRaises(ValueError):
            table.addRow(["a", "b", "c"])
        with self.assertRaises(TypeError):
            table.addRow(["a"], colour="#ff0000")
        table.addRow(["a"])
        with self.assertRaises(ValueError):
            table.addRow(["h"], header=True)


class ImpressTest(helpers.DocumentTestCase):
    def test_slides_round_trip(self):
        doc = ooolib.Impress()
        doc.content.activeSlide.setTitle("First")
        doc.content.activeSlide.addContent("Point one")
        doc.content.addSlide("Second Slide")
        doc.content.activeSlide.setTitle("Second")
        filename = self.export(doc, "impress.odp")
        info = ooolib.openDocument(filename)
        self.assertEqual(len(info.pages), 2)
        self.assertEqual(info.pages[1].name, "Second Slide")
        self.assertEqual(info.pages[0].getText(), "First\nPoint one")
        titles = [shape.text for shape in info.getShapes() if shape.presentationClass == "title"]
        self.assertEqual(titles, ["First", "Second"])


if __name__ == "__main__":
    unittest.main()
