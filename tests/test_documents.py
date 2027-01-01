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
import re
import unittest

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
        self.assertIn('style:column-width="2in" style:rel-column-width="2000*"', content)
        self.assertIn('style:column-width="1in" style:rel-column-width="1000*"', content)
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
