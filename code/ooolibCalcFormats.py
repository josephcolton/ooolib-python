#!/usr/bin/python3
#################################################################################
# ooolib-python - Python module for creating Open Document Format documents.    #
# Copyright (C) 2006-2026  Joseph Colton                                        #
#                                                                               #
# You can contact me by email at josephcolton@gmail.com                         #
#################################################################################

# Import python modules
import re

# Import ooolib-python modules
import ooolibXML

###################################
# ooolib-python Calc Cell Formats #
###################################
# A cell format is a tuple that starts with its kind, such as ("percent", 2).
# Tuples can be compared, so cells with the same format share one style.
MAX_DECIMALS = 20

# The format given to dates without a time, unless another one is chosen
DEFAULT_DATE_FORMAT = ("date", "YYYY-MM-DD")

def checkDecimals(decimals):
    if isinstance(decimals, bool) or not isinstance(decimals, int) or not 0 <= decimals <= MAX_DECIMALS:
        raise ValueError("decimals must be a whole number from 0 to %d, not %r" % (MAX_DECIMALS, decimals))
    return decimals

def numberFormat(decimals, thousands):
    return ("number", checkDecimals(decimals), bool(thousands))

def percentFormat(decimals):
    return ("percent", checkDecimals(decimals))

def currencyFormat(symbol, decimals, thousands, symbolAfter):
    return ("currency", str(symbol), checkDecimals(decimals), bool(thousands), bool(symbolAfter))

def dateFormat(pattern):
    parseDatePattern(pattern) # Raises ValueError if the pattern is not understood
    return ("date", pattern)

#################
# Date Patterns #
#################
# Date codes mapped to (element, style, textual month)
DATE_CODES = {
    "YYYY": ("number:year", "long", False),
    "YY": ("number:year", None, False),
    "MMMM": ("number:month", "long", True),
    "MMM": ("number:month", None, True),
    "MM": ("number:month", "long", False),
    "M": ("number:month", None, False),
    "DDDD": ("number:day-of-week", "long", False),
    "DDD": ("number:day-of-week", None, False),
    "DD": ("number:day", "long", False),
    "D": ("number:day", None, False),
    "HH": ("number:hours", "long", False),
    "H": ("number:hours", None, False),
    "SS": ("number:seconds", "long", False),
    "S": ("number:seconds", None, False),
    "AM/PM": ("number:am-pm", None, False),
}
MINUTE_CODES = {"MM": ("number:minutes", "long", False), "M": ("number:minutes", None, False)}

datePattern = re.compile(r'"([^"]*)"|(AM/PM|Y+|M+|D+|H+|S+)|([^A-Za-z"]+)', re.IGNORECASE)

def parseDatePattern(pattern):
    """Split a date pattern such as 'D MMM YYYY' into (code, text) parts.

    code is a (element, style, textual) tuple, or None for plain text."""
    if not isinstance(pattern, str) or not pattern:
        raise ValueError("Date format must be a string such as 'YYYY-MM-DD', not %r" % (pattern,))
    parts = []  # [code name or None, text]
    position = 0
    while position < len(pattern):
        match = datePattern.match(pattern, position)
        if match is None:
            raise ValueError("Unknown text %r in date format %r (put plain text in double quotes)"
                             % (pattern[position:], pattern))
        quoted, code, plain = match.groups()
        if code is not None:
            code = code.upper()
            if code not in DATE_CODES:
                raise ValueError("Unknown code %r in date format %r" % (code, pattern))
            parts.append([code, None])
        else:
            text = plain if quoted is None else quoted
            # The file format allows one piece of text between codes
            if parts and parts[-1][0] is None:
                parts[-1][1] += text
            else:
                parts.append([None, text])
        position = match.end()
    # M and MM are minutes next to hours or seconds, and months everywhere else
    codes = [part for part in parts if part[0] is not None]
    if not codes:
        raise ValueError("Date format %r has no date or time codes" % pattern)
    names = [part[0] for part in codes]
    parsed = []
    number = 0
    for code, text in parts:
        if code is None:
            parsed.append((None, text))
            continue
        before = names[number - 1] if number else ""
        after = names[number + 1] if number + 1 < len(names) else ""
        number += 1
        if code in MINUTE_CODES and (before in ("H", "HH") or after in ("S", "SS")):
            parsed.append((MINUTE_CODES[code], None))
        else:
            parsed.append((DATE_CODES[code], None))
    return parsed

##################
# XML Generation #
##################
def addText(parent, text):
    if text: parent.addChild(ooolibXML.Element("number:text", ooolibXML.escapeText(text)))

def addNumber(parent, decimals, thousands=False):
    number = parent.addChild(ooolibXML.Element("number:number"))
    number.setAttribute("number:decimal-places", str(decimals))
    number.setAttribute("number:min-decimal-places", str(decimals))
    number.setAttribute("number:min-integer-digits", "1")
    if thousands: number.setAttribute("number:grouping", "true")

def createDataStyle(parent, name, cellFormat):
    """Add the data style (number:number-style, number:date-style, ...) for a cell format."""
    kind = cellFormat[0]
    elementName = {"number": "number:number-style", "percent": "number:percentage-style",
                   "currency": "number:currency-style", "date": "number:date-style"}[kind]
    style = parent.addChild(ooolibXML.Element(elementName))
    style.setAttribute("style:name", name)
    if kind == "number":
        addNumber(style, cellFormat[1], cellFormat[2])
    elif kind == "percent":
        addNumber(style, cellFormat[1])
        addText(style, "%")
    elif kind == "currency":
        symbol, decimals, thousands, symbolAfter = cellFormat[1:]
        symbolElement = ooolibXML.Element("number:currency-symbol", ooolibXML.escapeText(symbol))
        if symbolAfter:
            addNumber(style, decimals, thousands)
            addText(style, " ")
            style.addChild(symbolElement)
        else:
            style.addChild(symbolElement)
            addNumber(style, decimals, thousands)
    elif kind == "date":
        for code, text in parseDatePattern(cellFormat[1]):
            if code is None:
                addText(style, text)
                continue
            element = style.addChild(ooolibXML.Element(code[0]))
            if code[1]: element.setAttribute("number:style", code[1])
            if code[2]: element.setAttribute("number:textual", "true")
    return style
