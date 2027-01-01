#!/usr/bin/python3
#################################################################################
# ooolib-python - Python module for creating Open Document Format documents.    #
# Copyright (C) 2006-2026  Joseph Colton                                        #
#                                                                               #
# You can contact me by email at josephcolton@gmail.com                         #
#################################################################################

# Import python modules
import re

#############################
# ooolib-python XML Escaping #
#############################
# Characters XML 1.0 does not allow, even escaped: most control characters,
# surrogates, and two noncharacters
INVALID_XML_CHARS = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")

def escapeText(text):
    """Escape a value for use as XML element text.

    Characters that XML does not allow are removed. None becomes empty text."""
    if text is None: return ""
    text = INVALID_XML_CHARS.sub("", str(text))
    text = text.replace("&", "&amp;")
    text = text.replace("<", "&lt;")
    text = text.replace(">", "&gt;")
    return text

def escapeAttribute(value):
    """Escape a value for use inside a double-quoted XML attribute."""
    value = escapeText(value)
    value = value.replace('"', "&quot;")
    value = value.replace("'", "&apos;")
    # Without this, tabs and line breaks in attributes are read back as spaces
    value = value.replace("\t", "&#9;").replace("\n", "&#10;").replace("\r", "&#13;")
    return value

def escapeParagraphText(text):
    """Escape a value for use as text:p / text:h content.

    ODF collapses whitespace inside paragraphs, so tabs, line breaks, and
    runs of spaces are converted to text:tab, text:line-break, and text:s."""
    if text is None: return ""
    text = str(text).replace("\r\n", "\n").replace("\r", "\n")
    parts = []
    for segment in re.split(r"([\t\n])", text):
        if segment == "\t":
            parts.append("<text:tab/>")
        elif segment == "\n":
            parts.append("<text:line-break/>")
        else:
            parts.append(escapeSpaces(escapeText(segment)))
    return "".join(parts)

def escapeSpaces(text):
    """Convert spaces that ODF would collapse into text:s elements."""
    def replaceRun(match):
        count = len(match.group(0))
        # Spaces at the start or end of a segment are always collapsed
        if match.start() == 0 or match.end() == len(text):
            return spaceElement(count)
        # One space between words is kept, extra spaces are collapsed
        if count == 1: return " "
        return " " + spaceElement(count - 1)
    return re.sub(r" +", replaceRun, text)

def spaceElement(count):
    if count == 1: return "<text:s/>"
    return "<text:s text:c=\"%d\"/>" % count

############################
# ooolib-python XML Prolog #
############################
class Prolog:
    """Prolog - XML prolog element

    Create a special XML element prolog
    """
    def __init__(self, name, default=True):
        # Parameters
        self.name = name
        # Internal variables
        self.attributes = None
        # Default prolog
        self.initDefault()

    def initDefault(self):
        self.setAttribute("version", "1.0")
        self.setAttribute("encoding", "UTF-8")

    ###########
    # Element #
    ###########
    def getElementName(self):
        return self.name

    def setElementName(self, name):
        self.name = name

    ##############
    # Attributes #
    ##############
    def setAttribute(self, name, value):
        # Mark element as having attributes
        if (self.attributes == None):
            self.attributes = {}
        # Add attribute to attributes dictionary
        self.attributes[name] = value
        # Return element for chaining
        return self

    def getAttribute(self, name, default=None):
        # Make sure we have attributes
        if (self.attributes == None): return default
        # Make sure we have this attribute
        if name in self.attributes:
            return self.attributes[name]
        # Return default value
        return default

    def removeAttribute(self, name, default=None):
        # Make sure we have attributes
        if (self.attributes == None): return default
        # Make sure we have this attribute
        if name in self.attributes:
            return self.attributes.pop(name)
        # Return default value
        return default

    def __attributeString(self):
        attributeStr = ""
        # No attrinbutes
        if (self.attributes == None):
            return attributeStr
        # Has attributes
        for name in self.attributes:
            value = self.attributes[name]
            attributeStr += " %s=\"%s\"" % (name, escapeAttribute(value))
        # Return attribute string
        return attributeStr

    #####################
    # String Conversion #
    #####################
    def toString(self, indent=False):
        # Get attribute string
        attributeStr = self.__attributeString()

        # Create XML string
        xmlString = "<?%s%s?>\n" % (self.name, attributeStr)
        # Return string
        return xmlString

#############################
# ooolib-python XML Element #
#############################
class Element:
    """Element - XML element creation

    Used to create XML elements for use in ooolib-python document files.
    """
    def __init__(self, name, text=None):
        # Default values
        self.indentChar = " "
        self.indentCharNum = 1
        self.indentEndline = "\n"
        # Parameters
        self.name = name
        self.text = text
        # Internal variables
        self.attributes = None
        self.children = None

    def config(self, name, value):
        # XML Display Indentation
        if (name == "indentChar"): self.indentChar = str(value)
        if (name == "indentCharNum"): self.indentCharNum = int(value)
        if (name == "indentEndline"): self.indentEndline = str(value)

    ###########
    # Element #
    ###########
    def getElementName(self):
        return self.name

    def setElementName(self, name):
        self.name = name

    ########
    # Text #
    ########
    def setText(self, text):
        self.text = text

    def getText(self):
        return self.text

    def removeText(self):
        text = self.text
        self.text = None
        return text

    ##############
    # Attributes #
    ##############
    def setAttribute(self, name, value):
        # Mark element as having attributes
        if (self.attributes == None):
            self.attributes = {}
        # Add attribute to attributes dictionary
        self.attributes[name] = value
        # Return element for chaining
        return self

    def getAttribute(self, name, default=None):
        # Make sure we have attributes
        if (self.attributes == None): return default
        # Make sure we have this attribute
        if name in self.attributes:
            return self.attributes[name]
        # Return default value
        return default

    def removeAttribute(self, name, default=None):
        # Make sure we have attributes
        if (self.attributes == None): return default
        # Make sure we have this attribute
        if name in self.attributes:
            return self.attributes.pop(name)
        # Return default value
        return default

    def __attributeString(self):
        attributeStr = ""
        # No attrinbutes
        if (self.attributes == None):
            return attributeStr
        # Has attributes
        for name in self.attributes:
            value = self.attributes[name]
            attributeStr += " %s=\"%s\"" % (name, escapeAttribute(value))
        # Return attribute string
        return attributeStr

    ############
    # Children #
    ############
    def addChild(self, child):
        # Mark element as having children
        if (self.children == None):
            self.children = []
        # Add child to element
        self.children.append(child)
        # Return child
        return child

    def removeChild(self, child):
        # Only remove children if they exist
        if (self.children == None): return
        # Try to remove child
        self.children.remove(child)
        # Return child
        return child

    def clearChildren(self):
        # Remove all children
        self.children = None

    def removeChildIndex(self, index):
        # Only remove children if they exist
        if (self.children == None): return
        # Make sure index is an integer
        index = int(index)
        # Make index is valid
        count = len(self.children)
        if (index < -count): return # From back
        if (index >= count): return # From front
        # Remove the index
        child = self.children.pop(index)
        # Return child
        return child

    ##########################
    # Special Style Children #
    ##########################
    def addStyle(self, styleName, styleFamily=None, parentStyleName=None):
        child = self.addChild(Element("style:style"))
        child.setAttribute("style:name", styleName)
        if (styleFamily != None): child.setAttribute("style:family", styleFamily)
        if (parentStyleName != None): child.setAttribute("style:parent-style-name", parentStyleName)
        return child

    ##########################
    # Special Table Children #
    ##########################
    def addTableCellFloat(self, value, styleName=None):
        child = self.addChild(Element("table:table-cell"))
        if styleName: child.setAttribute("table:style-name", styleName)
        child.setAttribute("office:value-type", "float")
        child.setAttribute("office:value", value)
        child.setAttribute("calcext:value-type", "float")
        # Display text
        child.addChild(Element("text:p", value))
        return child

    def addTableCellString(self, value, styleName=None, plainText=None):
        """Add a cell holding value, which is already escaped. plainText is the same text
        before it was escaped."""
        child = self.addChild(Element("table:table-cell"))
        if styleName: child.setAttribute("table:style-name", styleName)
        child.setAttribute("office:value-type", "string")
        child.setAttribute("calcext:value-type", "string")
        # LibreOffice Calc drops text:tab, and takes the text from this attribute instead
        if plainText is not None and "\t" in plainText:
            child.setAttribute("office:string-value", plainText.replace("\r\n", "\n").replace("\r", "\n"))
        # Display text. Spreadsheets need a paragraph for each line, they ignore text:line-break
        for line in value.split("<text:line-break/>"):
            child.addChild(Element("text:p", line))
        return child

    def addTableCellDate(self, value, styleName=None):
        child = self.addChild(Element("table:table-cell"))
        if styleName: child.setAttribute("table:style-name", styleName)
        child.setAttribute("office:value-type", "date")
        child.setAttribute("office:date-value", value.isoformat())
        child.setAttribute("calcext:value-type", "date")
        # Display text
        child.addChild(Element("text:p", value.isoformat()))
        return child

    def addTableCellFormula(self, value, styleName=None):
        child = self.addChild(Element("table:table-cell"))
        if styleName: child.setAttribute("table:style-name", styleName)
        child.setAttribute("table:formula", value)
        child.setAttribute("office:value-type", "float")
        child.setAttribute("office:value", "0")
        child.setAttribute("calcext:value-type", "float")
        # Display text
        child.addChild(Element("text:p"))
        return child

    #####################
    # String Conversion #
    #####################
    def toString(self, indent=False, level=0):
        # Indentation formatting
        if (indent):
            indentPre = self.indentChar * self.indentCharNum * level
            indentPost = self.indentEndline
        else:
            indentPre = ""
            indentPost = ""

        # Get attribute string
        attributeStr = self.__attributeString()

        # Element Text
        if (self.text == None): text = ""
        else: text = self.text

        # Create XML string (joined from parts so large documents stay fast)
        parts = ["%s<%s%s" % (indentPre, self.name, attributeStr)]
        if (self.children == None):
            if (self.text == None):
                # No children or text
                parts.append("/>%s" % indentPost)
            else:
                # No children, but text
                parts.append(">%s</%s>%s" % (text, self.name, indentPost))
        else:
            if (self.text == None):
                # Children, but no text
                parts.append(">%s" % indentPost)
                for child in self.children:
                    parts.append(child.toString(indent, level+1))
                parts.append("%s</%s>%s" % (indentPre, self.name, indentPost))
            else:
                # Children and text (this is a mess)
                parts.append(">%s" % text)
                for child in self.children:
                    parts.append(child.toString(indent=False))
                parts.append("</%s>%s" % (self.name, indentPost))
        # Return string
        return "".join(parts)


###################
# Execute to Test #
###################
if __name__ == "__main__":
    # XML Prolog
    p = Prolog("xml")

    # Main Element
    x = Element("element")
    x.setAttribute("attrib1", 1)
    x.setAttribute("attrib2", "xyz")
    # Child 1
    c1 = Element("child1", "Some text")
    c1.setAttribute("attrib3", "123")
    x.addChild(c1)
    # Child 2
    c2 = Element("child2")
    c2.setAttribute("attrib4", "abc")
    x.addChild(c2)
    # Child 3
    c3 = Element("child3")
    x.addChild(c3)
    # Get the resulting string
    string0 = p.toString()
    string1 = x.toString(indent=True)
    string2 = x.toString()

    print("XML prolog:")
    print(string0)

    print("XML document with indentation:")
    print(string1)

    print("XML document without indentation:")
    print(string2)
