#################################################################################
# ooolib-python - Python module for creating Open Document Format documents.    #
# Copyright (C) 2006-2026  Joseph Colton                                        #
#                                                                               #
# You can contact me by email at josephcolton@gmail.com                         #
#################################################################################
"""Checks documents with LibreOffice itself. Skipped when soffice is not installed,
or when the OOOLIB_SKIP_LIBREOFFICE environment variable is set (these tests are slow)."""

# Import python modules
import datetime
import os
import pathlib
import re
import shutil
import subprocess
import unittest
import zipfile

# Import test helpers (also puts code/ on the path)
import helpers
import ooolib

def findSoffice():
    """Return the path of LibreOffice, or None. The Windows installer does not add it to PATH."""
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found: return found
    for variable in ("ProgramFiles", "ProgramFiles(x86)"):
        folder = os.environ.get(variable)
        if folder:
            found = os.path.join(folder, "LibreOffice", "program", "soffice.com")
            if os.path.exists(found): return found
    return None

SOFFICE = findSoffice()

@unittest.skipIf(SOFFICE is None, "LibreOffice (soffice) is not installed")
@unittest.skipIf(os.environ.get("OOOLIB_SKIP_LIBREOFFICE"), "OOOLIB_SKIP_LIBREOFFICE is set")
class LibreOfficeTest(helpers.DocumentTestCase):
    def convert(self, filename, outputFormat, exportFilter=""):
        """Convert filename with LibreOffice and return the new file's path.

        exportFilter is an optional LibreOffice filter name and its options."""
        outputDir = self.path("converted")
        profile = pathlib.Path(self.path("profile")).resolve().as_uri()
        subprocess.run([SOFFICE, "-env:UserInstallation=" + profile, "--headless",
                        "--convert-to", outputFormat + exportFilter, "--outdir", outputDir, filename],
                       capture_output=True, timeout=180)
        base = os.path.splitext(os.path.basename(filename))[0]
        converted = os.path.join(outputDir, base + "." + outputFormat)
        self.assertTrue(os.path.exists(converted), "LibreOffice could not convert %s" % filename)
        return converted

    def breakConnectorEnds(self, filename):
        """Set every connector end point to 0 so a passing test proves LibreOffice
        routed the connectors from the shapes they are attached to."""
        with zipfile.ZipFile(filename) as archive:
            files = [(info.filename, archive.read(info.filename)) for info in archive.infolist()]
        with zipfile.ZipFile(filename, "w") as archive:
            for name, data in files:
                if name == "content.xml":
                    data = re.sub(rb'(svg:[xy][12])="[^"]*"', rb'\1="0in"', data)
                compression = zipfile.ZIP_STORED if name == "mimetype" else zipfile.ZIP_DEFLATED
                archive.writestr(name, data, compression)

    def test_libreoffice_opens_every_type(self):
        documents = []
        calc = ooolib.Calc()
        calc.content.activeTable.setCellText(1, 1, "Hello & <goodbye>")
        documents.append((calc, "calc.ods"))
        writer = ooolib.Writer()
        writer.content.addParagraph("  Spaces\tand tabs", fontname="Liberation Mono")
        writer.content.addTable([["A", {"text": "B", "colspan": 2}], ["1", "2", "3"]], headerRows=1)
        documents.append((writer, "writer.odt"))
        impress = ooolib.Impress()
        impress.content.activeSlide.setTitle("Slide")
        documents.append((impress, "impress.odp"))
        draw = ooolib.Draw()
        draw.content.activePage.addRectangle(1, 1, 2, 1, text="Box")
        documents.append((draw, "draw.odg"))
        for doc, filename in documents:
            with self.subTest(filename):
                pdf = self.convert(self.export(doc, filename), "pdf")
                self.assertGreater(os.path.getsize(pdf), 0)

    def test_calc_formats_are_displayed(self):
        doc = ooolib.Calc()
        table = doc.content.activeTable
        # Only formats that look the same whatever language LibreOffice uses
        table.setCellFloat(1, 1, 0.25)
        table.setCellPercentFormat(1, 1, decimals=0)
        table.setCellFloat(2, 1, -5)
        table.setCellCurrencyFormat(2, 1, "$", decimals=0)
        table.setCellDate(3, 1, datetime.date(2026, 1, 2))
        table.setCellDate(4, 1, datetime.datetime(2026, 1, 2, 15, 4, 5))
        table.setCellDateFormat(4, 1, "YYYY-M-D HH:MM:SS")
        table.setCellFormulaCustom(5, 1, "of:=[.A1]*2")
        table.setCellPercentFormat(5, 1, decimals=0)
        # Comma separated, double quotes, UTF-8, from line 1, no column formats, default
        # language, quote only when needed, no number detection, save cells as shown
        shown = ":Text - txt - csv (StarCalc):44,34,76,1,,0,false,false,true"
        with open(self.convert(self.export(doc, "formats.ods"), "csv", shown), encoding="UTF-8") as csvFile:
            self.assertEqual(csvFile.read().split("\n"), ["25%", "-$5", "2026-01-02", "2026-1-2 15:04:05", "50%", ""])

    def test_calc_rows_grow_to_fit(self):
        doc = ooolib.Calc()
        table = doc.content.activeTable
        table.setCellText(1, 1, "Large")
        table.setCellFontSize(1, 1, "24pt")
        table.setCellText(2, 1, "one\ntwo\nthree")
        table.setCellText(3, 1, "fixed")
        table.setRowHeight(3, "1in")
        content = self.readZipString(self.convert(self.export(doc, "rows.ods"), "ods"), "content.xml")
        heights = dict(re.findall(r'<style:style style:name="(\w+)" style:family="table-row">'
                                  r'<style:table-row-properties style:row-height="([^"]+)"', content))
        rows = [ooolib.convertLength(heights[name])
                for name in re.findall(r'<table:table-row table:style-name="(\w+)"', content)[:3]]
        self.assertGreater(rows[0], 0.33) # 24pt
        self.assertGreater(rows[1], 0.41) # Three lines of 10pt
        self.assertAlmostEqual(rows[2], 1, places=2)

    def test_calc_keeps_tabs_and_line_breaks(self):
        texts = ["a\tb", "one\ttwo\nthree & <four>", "no tabs\nhere"]
        doc = ooolib.Calc()
        for row, text in enumerate(texts, start=1):
            doc.content.activeTable.setCellText(row, 1, text)
        resaved = ooolib.openDocument(self.convert(self.export(doc, "tabs.ods"), "ods"))
        self.assertEqual(resaved.getText(), "\n".join(texts))

    def test_calc_formulas_use_wildcards(self):
        doc = ooolib.Calc()
        table = doc.content.activeTable
        for row, text in enumerate(("apple", "apricot", "banana"), start=1):
            table.setCellText(row, 1, text)
        table.setCellFormulaCustom(4, 1, 'of:=COUNTIF([.A1:.A3];"ap*")')
        with open(self.convert(self.export(doc, "wildcards.ods"), "csv"), encoding="UTF-8") as csvFile:
            self.assertEqual(csvFile.read().split(), ["apple", "apricot", "banana", "2"])

    def test_writer_images_survive_libreoffice_save(self):
        doc = ooolib.Writer()
        doc.styles.setPageSize("210mm", "297mm")
        doc.styles.setPageOrientation("landscape")
        doc.content.addImage(helpers.makePNG(96, 48), width="2in", name="Picture")
        doc.content.addImage(helpers.SVG, name="Vector")
        resaved = self.convert(self.export(doc, "images.odt"), "odt")
        info = ooolib.openDocument(resaved)
        self.assertEqual(info.pageLayout["orientation"], "landscape")
        self.assertAlmostEqual(ooolib.convertLength(info.pageLayout["width"], "mm"), 297, places=0)
        self.assertIn(helpers.makePNG(96, 48), [info.readImage(image["name"]) for image in info.images])
        content = self.readZipString(resaved, "content.xml")
        for name, width, height in (("Picture", 2, 1), ("Vector", 2, 1)):
            frame = re.search(r'<draw:frame [^>]*draw:name="%s"[^>]*>' % name, content).group(0)
            self.assertIn('text:anchor-type="as-char"', frame)
            for side, expected in (("width", width), ("height", height)):
                actual = ooolib.convertLength(re.search(r'svg:%s="([^"]+)"' % side, frame).group(1))
                self.assertAlmostEqual(actual, expected, places=2)

    def test_writer_column_widths(self):
        widths = [1, 1.5, 1.5, 0.5]
        doc = ooolib.Writer()
        doc.content.addTable([["a", "b", "c", "d"]], columnWidths=widths)
        content = self.readZipString(self.convert(self.export(doc, "widths.odt"), "odt"), "content.xml")
        styles = dict(re.findall(r'<style:style style:name="([^"]+)" style:family="table-column">'
                                 r'<style:table-column-properties style:column-width="([^"]+)"', content))
        actual = []
        for column in re.findall(r"<table:table-column [^>]*>", content):
            repeated = re.search(r'number-columns-repeated="(\d+)"', column)
            width = ooolib.convertLength(styles[re.search(r'table:style-name="([^"]+)"', column).group(1)])
            actual += [width] * (int(repeated.group(1)) if repeated else 1)
        self.assertEqual(len(actual), 4)
        for width, expected in zip(actual, widths):
            self.assertAlmostEqual(width, expected, places=2)

    def test_impress_survives_libreoffice_save(self):
        doc = ooolib.Impress()
        doc.styles.setPageSize("13.333in", "7.5in")
        slide = doc.content.activeSlide
        slide.setTitle("Title")
        slide.addRectangle(1, 3, 2, 1, name="A", text="A", rotation=20)
        slide.addRectangle(6, 3, 2, 1, name="B", text="B")
        slide.addConnector("A", "B", startside="right", endside="left", endarrow="arrow")
        slide.addImage(helpers.makePNG(96, 96), 10, 3, name="Picture")
        doc.content.addSlide("Title Only", layout="title").setTitle("Only a title")
        doc.content.addSlide("Blank", layout="blank").addRectangle(1, 1, 2, 1, name="Box")
        resaved = self.convert(self.export(doc, "impress.odp"), "odp")
        # LibreOffice must keep the master page frames as placeholders, not turn them into shapes
        styles = self.readZipString(resaved, "styles.xml")
        master = re.search(r"<style:master-page.*?</style:master-page>", styles).group(0)
        for frame in re.findall(r"<draw:frame[^>]*>", master):
            self.assertIn("presentation:class", frame)
        info = ooolib.openDocument(resaved)
        self.assertEqual(info.pageLayout["width"], "33.866cm")
        slide = info.pages[0]
        self.assertAlmostEqual(slide.getShape("A").rotation, 20, places=3)
        self.assertEqual([(start.name, end.name) for (start, end, connector) in slide.getConnections()], [("A", "B")])
        self.assertEqual(info.readImage(slide.getShape("Picture")), helpers.makePNG(96, 96))
        # LibreOffice must not add title or content placeholders back to the other layouts
        def placeholders(page):
            return [shape.presentationClass for shape in page.shapes
                    if shape.presentationClass in ("title", "subtitle", "outline")]
        self.assertEqual(placeholders(info.getPage("Title Only")), ["title"])
        self.assertEqual(placeholders(info.getPage("Blank")), [])
        self.assertEqual([shape.name for shape in info.getPage("Blank").shapes if shape.name], ["Box"])

    def test_reading_a_slide_table(self):
        doc = ooolib.Impress()
        original = self.export(doc, "original.odp")
        table = ('<draw:frame draw:name="Table" svg:x="1in" svg:y="4in" svg:width="4in" svg:height="1in">'
                 '<table:table xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"><table:table-column/>'
                 '<table:table-row><table:table-cell><text:p>Cell</text:p></table:table-cell></table:table-row>'
                 '</table:table></draw:frame></draw:page>')
        filename = self.path("table.odp")
        with zipfile.ZipFile(original) as source, zipfile.ZipFile(filename, "w") as target:
            for name in source.namelist():
                target.writestr(name, source.read(name).replace(b"</draw:page>", table.encode("UTF-8")))
        # LibreOffice adds a preview image to the table
        shape = ooolib.openDocument(self.convert(filename, "odp")).pages[0].getShape("Table")
        self.assertEqual((shape.type, shape.text), ("table", "Cell"))

    def test_draw_survives_libreoffice_save(self):
        doc = ooolib.Draw()
        page = doc.content.activePage
        doc.styles.setPageSize("8.5in", "11in")
        page.addRectangle(2, 3, 1.5, 0.5, name="Rotated", text="Turn", rotation=30)
        page.addPolygon([(1, 1), (3, 1), (2, 2.5)], name="Triangle")
        page.addLine(1, 5, 4, 5, name="Arrow", linestyle="dash", endarrow="arrow")
        group = page.addGroup(name="Group")
        group.addEllipse(5, 5, 1, 1, name="Inside", text="  two  spaces")
        # Deliberately start the connector on the left of "Triangle", which is far from "Inside"
        page.addConnector("Triangle", "Inside", startside="left", endside="top", endarrow="arrow", name="Link")
        page.addImage(helpers.makePNG(96, 48), 6, 1, name="Picture")
        page.addImage(helpers.SVG, 6, 3, width=1, name="Vector")
        filename = self.export(doc, "draw.odg")
        self.breakConnectorEnds(filename)
        resaved = ooolib.openDocument(self.convert(filename, "odg"))
        # LibreOffice must have loaded both images (it keeps their size and data)
        picture = resaved.pages[0].getShape("Picture")
        for actual, wanted in zip(picture.getBounds("in"), (6, 1, 1, 0.5)):
            self.assertAlmostEqual(actual, wanted, places=2)
        self.assertEqual(resaved.readImage(picture), helpers.makePNG(96, 48))
        vector = resaved.pages[0].getShape("Vector")
        self.assertAlmostEqual(vector.getBounds("in")[3], 0.5, places=2)
        self.assertEqual(resaved.readImage(vector), helpers.SVG)
        start, end, link = resaved.pages[0].getConnections()[0]
        self.assertEqual((start.name, end.name, link.startSide, link.endSide), ("Triangle", "Inside", "left", "top"))
        # LibreOffice routes connectors from the shapes; the ends must sit on the chosen sides
        self.assertAlmostEqual(link.getLength("x1"), 1, places=2)
        self.assertAlmostEqual(link.getLength("y1"), 1.75, places=2)
        self.assertAlmostEqual(link.getLength("x2"), 5.5, places=2)
        self.assertAlmostEqual(link.getLength("y2"), 5, places=2)
        self.assertEqual(resaved.pageLayout["orientation"], "portrait")
        rotated = resaved.pages[0].getShape("Rotated")
        self.assertAlmostEqual(rotated.rotation, 30, places=3)
        for actual, wanted in zip(rotated.getBounds("in"), (2, 3, 1.5, 0.5)):
            self.assertAlmostEqual(actual, wanted, places=2)
        self.assertEqual(rotated.text, "Turn")
        triangle = resaved.pages[0].getShape("Triangle")
        self.assertAlmostEqual(triangle.getPoints("in")[2][1], 2.5, places=2)
        arrow = resaved.pages[0].getShape("Arrow")
        self.assertEqual((arrow.strokeDash, arrow.markerEnd), ("Dash", "Arrow"))
        self.assertEqual(resaved.pages[0].getShape("Inside").text, "  two  spaces")
        self.assertEqual(resaved.pages[0].getShape("Group").type, "group")


if __name__ == "__main__":
    unittest.main()
