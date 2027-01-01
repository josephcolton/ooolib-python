#!/usr/bin/python3
# Writer Example 04 - Images, page size, orientation, and margins

import sys
sys.path.append('../code')
import ooolib

# Create the document on landscape A4 paper
doc = ooolib.Writer()
doc.meta.setTitle("Writer Example 4")
doc.styles.setPageSize("210mm", "297mm")
doc.styles.setPageOrientation("landscape")
doc.styles.setPageMargins("20mm", top="15mm")

# An SVG image kept in memory as bytes; a file name such as "photo.jpg" works too
logo = b"""<svg xmlns="http://www.w3.org/2000/svg" width="2in" height="1in" viewBox="0 0 200 100">
<rect width="200" height="100" rx="15" fill="#4472c4"/>
<circle cx="100" cy="50" r="35" fill="#ffd966"/>
</svg>"""

doc.content.addHeading("Images", level=1)
doc.content.addParagraph("An image at its natural size:")
doc.content.addImage(logo)

doc.content.addParagraph("A wider one, centered, with a caption:")
doc.content.addImage(logo, width="4in", align="center", name="Logo", spaceBefore="0.1in", keepWithNext=True)
doc.content.addParagraph("Figure 1: The logo", italic=True, align="center")

# Write out the document
doc.export("writer-example04.odt")
print("Created writer-example04.odt")
