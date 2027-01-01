#!/usr/bin/python3
# Calc Example 09 - Number, currency, percent, and date formats

import sys, datetime
sys.path.append('../code')
import ooolib

# Create the document
doc = ooolib.Calc()
sheet = doc.content.activeTable
sheet.setColumnWidth(1, "2in")
sheet.setColumnWidth(2, "2.5in")

# Numbers
sheet.setCellText(1, 1, "Two decimal places")
sheet.setCellFloat(1, 2, 1234.5)
sheet.setCellNumberFormat(1, 2)

sheet.setCellText(2, 1, "Thousands separators")
sheet.setCellFloat(2, 2, 1234567)
sheet.setCellNumberFormat(2, 2, decimals=0, thousands=True)

# Money
sheet.setCellText(3, 1, "Dollars")
sheet.setCellFloat(3, 2, 1234.5)
sheet.setCellCurrencyFormat(3, 2)

sheet.setCellText(4, 1, "Kroner")
sheet.setCellFloat(4, 2, 1234.5)
sheet.setCellCurrencyFormat(4, 2, "kr", symbolAfter=True)

# Percentages: 0.256 is 25.6%
sheet.setCellText(5, 1, "Percent")
sheet.setCellFloat(5, 2, 0.256)
sheet.setCellPercentFormat(5, 2, decimals=1)

# Dates and times
when = datetime.datetime(2027, 1, 5, 15, 30)
patterns = ["YYYY-MM-DD", "MM/DD/YYYY", "D MMM YYYY", "DDDD, MMMM D, YYYY", "H:MM AM/PM", '"Week of" MMM D']
for row, pattern in enumerate(patterns, start=6):
    sheet.setCellText(row, 1, pattern)
    sheet.setCellDate(row, 2, when)
    sheet.setCellDateFormat(row, 2, pattern)

# Write out the document
doc.export("calc-example09.ods")
