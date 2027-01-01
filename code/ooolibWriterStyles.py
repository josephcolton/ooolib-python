#!/usr/bin/python3
#################################################################################
# ooolib-python - Python module for creating Open Document Format documents.    #
# Copyright (C) 2006-2026  Joseph Colton                                        #
#                                                                               #
# You can contact me by email at josephcolton@gmail.com                         #
#################################################################################

# Import ooolib-python modules
import ooolibGlobal
import ooolibUnits
import ooolibXML
import ooolibWriterContent

##################################
# ooolib-python Writer Styles object #
##################################
class Styles:
    def __init__(self, global_object):
        self.global_object = global_object
        # Create XML components
        self.prolog = ooolibXML.Prolog("xml")
        # Office Document Styles
        self.documentStyles = ooolibXML.Element("office:document-styles")
        self.documentStyles.setAttribute("xmlns:office", "urn:oasis:names:tc:opendocument:xmlns:office:1.0")
        self.documentStyles.setAttribute("xmlns:style", "urn:oasis:names:tc:opendocument:xmlns:style:1.0")
        self.documentStyles.setAttribute("xmlns:text", "urn:oasis:names:tc:opendocument:xmlns:text:1.0")
        self.documentStyles.setAttribute("xmlns:fo", "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0")
        self.documentStyles.setAttribute("xmlns:svg", "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0")
        self.documentStyles.setAttribute("xmlns:meta", "urn:oasis:names:tc:opendocument:xmlns:meta:1.0")
        self.documentStyles.setAttribute("xmlns:dc", "http://purl.org/dc/elements/1.1/")
        self.documentStyles.setAttribute("xmlns:xlink", "http://www.w3.org/1999/xlink")
        self.documentStyles.setAttribute("xmlns:ooo", "http://openoffice.org/2004/office")
        self.documentStyles.setAttribute("xmlns:loext", "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0")
        self.documentStyles.setAttribute("office:version", "1.3")

        #####################
        # Font Face Declarations #
        #####################
        officeFonts = self.documentStyles.addChild(ooolibXML.Element("office:font-face-decls"))
        self.fontFaces = ooolibWriterContent.FontFaces(officeFonts)
        self.fontFaces.addFont("Liberation Serif")
        self.fontFaces.addFont("Liberation Sans")
        self.fontFaces.addFont("Liberation Mono")

        #################
        # Office Styles #
        #################
        officeStyles = self.documentStyles.addChild(ooolibXML.Element("office:styles"))

        # Default paragraph style
        defaultStyle = officeStyles.addChild(ooolibXML.Element("style:default-style"))
        defaultStyle.setAttribute("style:family", "paragraph")
        defaultParaProp = defaultStyle.addChild(ooolibXML.Element("style:paragraph-properties"))
        defaultParaProp.setAttribute("style:tab-stop-distance", "0.5in")
        defaultParaProp.setAttribute("style:writing-mode", "page")
        self.defaultTextProp = defaultTextProp = defaultStyle.addChild(ooolibXML.Element("style:text-properties"))
        defaultTextProp.setAttribute("style:font-name", "Liberation Serif")
        defaultTextProp.setAttribute("fo:font-size", "12pt")
        defaultTextProp.setAttribute("fo:language", "en")
        defaultTextProp.setAttribute("fo:country", "US")

        # Standard paragraph style (base for body text)
        styleStandard = officeStyles.addChild(ooolibXML.Element("style:style"))
        styleStandard.setAttribute("style:name", "Standard")
        styleStandard.setAttribute("style:family", "paragraph")
        styleStandard.setAttribute("style:class", "text")

        # Heading base style
        styleHeading = officeStyles.addChild(ooolibXML.Element("style:style"))
        styleHeading.setAttribute("style:name", "Heading")
        styleHeading.setAttribute("style:family", "paragraph")
        styleHeading.setAttribute("style:parent-style-name", "Standard")
        styleHeading.setAttribute("style:next-style-name", "Standard")
        styleHeading.setAttribute("style:class", "text")
        headingParaProp = styleHeading.addChild(ooolibXML.Element("style:paragraph-properties"))
        headingParaProp.setAttribute("fo:margin-top", "0.165in")
        headingParaProp.setAttribute("fo:margin-bottom", "0.083in")
        headingParaProp.setAttribute("fo:keep-with-next", "always")
        self.headingTextProp = headingTextProp = styleHeading.addChild(ooolibXML.Element("style:text-properties"))
        headingTextProp.setAttribute("style:font-name", "Liberation Sans")
        headingTextProp.setAttribute("fo:font-weight", "bold")
        headingTextProp.setAttribute("style:font-weight-asian", "bold")
        headingTextProp.setAttribute("style:font-weight-complex", "bold")

        # Heading 1
        styleH1 = officeStyles.addChild(ooolibXML.Element("style:style"))
        styleH1.setAttribute("style:name", "Heading_20_1")
        styleH1.setAttribute("style:display-name", "Heading 1")
        styleH1.setAttribute("style:family", "paragraph")
        styleH1.setAttribute("style:parent-style-name", "Heading")
        styleH1.setAttribute("style:next-style-name", "Standard")
        styleH1.setAttribute("style:default-outline-level", "1")
        h1TextProp = styleH1.addChild(ooolibXML.Element("style:text-properties"))
        h1TextProp.setAttribute("fo:font-size", "24pt")
        h1TextProp.setAttribute("style:font-size-asian", "24pt")
        h1TextProp.setAttribute("style:font-size-complex", "24pt")

        # Heading 2
        styleH2 = officeStyles.addChild(ooolibXML.Element("style:style"))
        styleH2.setAttribute("style:name", "Heading_20_2")
        styleH2.setAttribute("style:display-name", "Heading 2")
        styleH2.setAttribute("style:family", "paragraph")
        styleH2.setAttribute("style:parent-style-name", "Heading")
        styleH2.setAttribute("style:next-style-name", "Standard")
        styleH2.setAttribute("style:default-outline-level", "2")
        h2TextProp = styleH2.addChild(ooolibXML.Element("style:text-properties"))
        h2TextProp.setAttribute("fo:font-size", "18pt")
        h2TextProp.setAttribute("style:font-size-asian", "18pt")
        h2TextProp.setAttribute("style:font-size-complex", "18pt")

        # Heading 3
        styleH3 = officeStyles.addChild(ooolibXML.Element("style:style"))
        styleH3.setAttribute("style:name", "Heading_20_3")
        styleH3.setAttribute("style:display-name", "Heading 3")
        styleH3.setAttribute("style:family", "paragraph")
        styleH3.setAttribute("style:parent-style-name", "Heading")
        styleH3.setAttribute("style:next-style-name", "Standard")
        styleH3.setAttribute("style:default-outline-level", "3")
        h3TextProp = styleH3.addChild(ooolibXML.Element("style:text-properties"))
        h3TextProp.setAttribute("fo:font-size", "14pt")
        h3TextProp.setAttribute("style:font-size-asian", "14pt")
        h3TextProp.setAttribute("style:font-size-complex", "14pt")

        # Heading 4
        styleH4 = officeStyles.addChild(ooolibXML.Element("style:style"))
        styleH4.setAttribute("style:name", "Heading_20_4")
        styleH4.setAttribute("style:display-name", "Heading 4")
        styleH4.setAttribute("style:family", "paragraph")
        styleH4.setAttribute("style:parent-style-name", "Heading")
        styleH4.setAttribute("style:next-style-name", "Standard")
        styleH4.setAttribute("style:default-outline-level", "4")
        h4TextProp = styleH4.addChild(ooolibXML.Element("style:text-properties"))
        h4TextProp.setAttribute("fo:font-size", "12pt")
        h4TextProp.setAttribute("fo:font-style", "italic")
        h4TextProp.setAttribute("style:font-size-asian", "12pt")
        h4TextProp.setAttribute("style:font-size-complex", "12pt")

        ###########################
        # Office Automatic Styles #
        ###########################
        officeAutomaticStyles = self.documentStyles.addChild(ooolibXML.Element("office:automatic-styles"))
        # Page layout: US Letter, 1" top/bottom margins, 1.25" left/right margins
        pageLayout = officeAutomaticStyles.addChild(ooolibXML.Element("style:page-layout"))
        pageLayout.setAttribute("style:name", "pm1")
        self.pageLayoutProp = pageLayout.addChild(ooolibXML.Element("style:page-layout-properties"))
        self.setPageSize("8.5in", "11in")
        self.setPageMargins(top="1in", bottom="1in", left="1.25in", right="1.25in")

        ########################
        # Office Master Styles #
        ########################
        officeMasterStyles = self.documentStyles.addChild(ooolibXML.Element("office:master-styles"))
        masterPage = officeMasterStyles.addChild(ooolibXML.Element("style:master-page"))
        masterPage.setAttribute("style:name", "Standard")
        masterPage.setAttribute("style:page-layout-name", "pm1")

    ##############
    # Page Setup #
    ##############
    def setPageSize(self, width, height, orientation=None):
        """Set the size of every page, e.g. ("210mm", "297mm") for A4. Numbers are inches.

        orientation is 'landscape' or 'portrait'; by default it is worked out from the size.
        To turn the page on its side, use setPageOrientation."""
        width, widthIn = self.pageLength(width, "page width", 0.1)
        height, heightIn = self.pageLength(height, "page height", 0.1)
        if orientation is None:
            orientation = "landscape" if widthIn > heightIn else "portrait"
        self.checkOrientation(orientation)
        self.pageLayoutProp.setAttribute("fo:page-width", width)
        self.pageLayoutProp.setAttribute("fo:page-height", height)
        self.pageLayoutProp.setAttribute("style:print-orientation", orientation)
        self.updateTextArea()

    def setPageOrientation(self, orientation):
        """Turn the page to 'landscape' or 'portrait', swapping its width and height if needed."""
        self.checkOrientation(orientation)
        width, height = self.getPageSize()
        isLandscape = ooolibUnits.convertLength(width) > ooolibUnits.convertLength(height)
        if isLandscape != (orientation == "landscape"):
            width, height = height, width
        self.setPageSize(width, height, orientation)

    def setPageMargins(self, margin=None, top=None, bottom=None, left=None, right=None):
        """Set the page margins. margin sets all four; top/bottom/left/right override it.
        Numbers are inches."""
        sides = (("top", top), ("bottom", bottom), ("left", left), ("right", right))
        lengths = []
        for side, value in sides:
            if value is None: value = margin
            if value is None: continue
            lengths.append((side, self.pageLength(value, "%s margin" % side, 0)[0]))
        for side, length in lengths:
            self.pageLayoutProp.setAttribute("fo:margin-%s" % side, length)
        self.updateTextArea()

    def getPageSize(self):
        """Return (width, height) as strings, e.g. ('8.5in', '11in')."""
        return (self.pageLayoutProp.getAttribute("fo:page-width"),
                self.pageLayoutProp.getAttribute("fo:page-height"))

    def checkOrientation(self, orientation):
        if orientation not in ("landscape", "portrait"):
            raise ValueError("orientation must be 'landscape' or 'portrait', not %r" % (orientation,))

    def pageLength(self, value, description, minimum):
        """Return (length string, inches), or raise ValueError if value is not usable."""
        length = ooolibUnits.formatLength(value)
        inches = ooolibUnits.convertLength(length)
        if inches is None or inches < minimum:
            raise ValueError("Invalid %s: %r" % (description, value))
        # Lengths in the file always need a unit
        if ooolibUnits.parseLength(length)[1] == "": length = ooolibUnits.formatLength(inches)
        return length, inches

    def updateTextArea(self):
        """Let the content know how much room is left between the margins, in inches."""
        def inches(name):
            return ooolibUnits.convertLength(self.pageLayoutProp.getAttribute(name, "0in"))
        width = inches("fo:page-width") - inches("fo:margin-left") - inches("fo:margin-right")
        height = inches("fo:page-height") - inches("fo:margin-top") - inches("fo:margin-bottom")
        self.global_object.setGlobalObjects("writerTextArea", (width, height))

    def setDefaultFont(self, fontname=None, fontsize=None):
        """Set the font (e.g. "DejaVu Sans") and/or size (e.g. "11pt") of the body text."""
        if fontname is not None:
            self.defaultTextProp.setAttribute("style:font-name", self.fontFaces.addFont(fontname))
        if fontsize is not None:
            fontsize = ooolibUnits.formatLength(fontsize, "pt") # Numbers are points
            self.defaultTextProp.setAttribute("fo:font-size", fontsize)
            self.defaultTextProp.setAttribute("style:font-size-asian", fontsize)
            self.defaultTextProp.setAttribute("style:font-size-complex", fontsize)

    def setHeadingFont(self, fontname):
        """Set the font used by every heading level."""
        self.headingTextProp.setAttribute("style:font-name", self.fontFaces.addFont(fontname))

    def toString(self, indent=False):
        stylesString = self.prolog.toString()
        stylesString += self.documentStyles.toString(indent)
        return stylesString


###################
# Execute to Test #
###################
if __name__ == "__main__":
    g = ooolibGlobal.Global()
    styles = Styles(g)

    string1 = styles.toString(indent=True)

    print("Writer Styles XML with indentation:")
    print(string1)
