/**
 * Exercises for the practice workbooks built by build-practice-files.js.
 * Every formula runs against the demo data on its formula page (A1:D7), and
 * every answer was checked in LibreOffice and in lib/formula-engine.ts.
 * answer: a value, or rows of values for a formula that spills.
*/

module.exports = {
  "and": [
    { task: "Row 3: is stock on hand below the reorder point AND the unit cost over 20?", formula: "=AND(B3<C3, D3>20)", answer: true },
    { task: "Row 7: is stock on hand over 50 AND still below the reorder point?", formula: "=AND(B7>50, B7<C7)", answer: true },
    { task: "Row 6: is stock on hand above the reorder point AND the unit cost over 100?", formula: "=AND(B6>C6, D6>100)", answer: true },
    { task: "Row 5: return \"Reorder\" if stock is below the reorder point and the unit cost is under 20, otherwise \"OK\".", formula: "=IF(AND(B5<C5, D5<20), \"Reorder\", \"OK\")", answer: "Reorder" },
  ],
  "averageif": [
    { task: "Average amount for the South region.", formula: "=AVERAGEIF(B2:B7, \"South\", D2:D7)", answer: 385 },
    { task: "Average of Adams's sales.", formula: "=AVERAGEIF(A2:A7, \"Adams\", D2:D7)", answer: 990 },
    { task: "Average of the amounts under 1,000.", formula: "=AVERAGEIF(D2:D7, \"<1000\")", answer: 635 },
    { task: "Average Widget sale, rounded to a whole number.", formula: "=ROUND(AVERAGEIF(C2:C7, \"Widget\", D2:D7), 0)", answer: 1280 },
  ],
  "concatenate": [
    { task: "Row 3: last name and city joined with \" - \" (Brennan - Cork).", formula: "=CONCATENATE(C3, \" - \", D3)", answer: "Brennan - Cork" },
    { task: "Row 4: first initial, a full stop, a space and the last name (P. Raman).", formula: "=CONCATENATE(LEFT(B4, 1), \". \", C4)", answer: "P. Raman" },
    { task: "Row 5: code, a space and the city.", formula: "=CONCATENATE(A5, \" \", D5)", answer: "SE-2211-B Glasgow" },
    { task: "Row 6: full name in capitals.", formula: "=CONCATENATE(UPPER(B6), \" \", UPPER(C6))", answer: "LENA FISCHER" },
  ],
  "countif": [
    { task: "How many sales are in the South region?", formula: "=COUNTIF(B2:B7, \"South\")", answer: 2 },
    { task: "How many amounts are under 500?", formula: "=COUNTIF(D2:D7, \"<500\")", answer: 2 },
    { task: "How many sales are for a product other than Widget?", formula: "=COUNTIF(C2:C7, \"<>Widget\")", answer: 3 },
    { task: "How many sales were made by reps whose name starts with B?", formula: "=COUNTIF(A2:A7, \"B*\")", answer: 2 },
  ],
  "countifs": [
    { task: "How many North orders are still Open?", formula: "=COUNTIFS(B2:B7, \"North\", C2:C7, \"Open\")", answer: 1 },
    { task: "How many Closed orders are over 10,000?", formula: "=COUNTIFS(C2:C7, \"Closed\", D2:D7, \">10000\")", answer: 2 },
    { task: "How many orders are between 7,000 and 10,000, inclusive?", formula: "=COUNTIFS(D2:D7, \">=7000\", D2:D7, \"<=10000\")", answer: 3 },
    { task: "How many Closed orders are outside the North region?", formula: "=COUNTIFS(B2:B7, \"<>North\", C2:C7, \"Closed\")", answer: 1 },
  ],
  "datedif": [
    { task: "Full years of service for M Chen (row 4) at the review date.", formula: "=DATEDIF(B4, C4, \"Y\")", answer: 6 },
    { task: "Full months of service for S Diaz (row 5).", formula: "=DATEDIF(B5, C5, \"M\")", answer: 11 },
    { task: "Days of service for J Brown (row 3).", formula: "=DATEDIF(B3, C3, \"D\")", answer: 500 },
    { task: "Months beyond the whole years for O Farid (row 6).", formula: "=DATEDIF(B6, C6, \"YM\")", answer: 7 },
  ],
  "eomonth": [
    { task: "Last day of the month for INV-203's invoice date.", formula: "=EOMONTH(B4, 0)", answer: 46081 },
    { task: "Last day of the month three months after INV-205's invoice date.", formula: "=EOMONTH(B6, 3)", answer: 46203 },
    { task: "First day of the month INV-204 was issued in.", formula: "=EOMONTH(B5, -1) + 1", answer: 46082 },
    { task: "INV-202: add the terms to the invoice date, then move that to month end.", formula: "=EOMONTH(B3 + C3, 0)", answer: 46112 },
  ],
  "filter": [
    { task: "List the order numbers that are still Open.", formula: "=FILTER(A2:A7, C2:C7=\"Open\")", answer: [["#1042"], ["#1043"]] },
    { task: "List the amounts of North orders that are Closed.", formula: "=FILTER(D2:D7, (B2:B7=\"North\") * (C2:C7=\"Closed\"))", answer: [[12400], [15250], [4880]] },
    { task: "List the order numbers under 8,000.", formula: "=FILTER(A2:A7, D2:D7<8000)", answer: [["#1045"], ["#1046"]] },
    { task: "Total of the Open orders, using FILTER inside SUM.", formula: "=SUM(FILTER(D2:D7, C2:C7=\"Open\"))", answer: 17700 },
    { task: "List West orders, or show \"None\" if there are none.", formula: "=FILTER(A2:A7, B2:B7=\"West\", \"None\")", answer: "None" },
  ],
  "if": [
    { task: "Row 3: return \"Reorder\" if stock is below the reorder point, otherwise \"OK\".", formula: "=IF(C3<D3, \"Reorder\", \"OK\")", answer: "Reorder" },
    { task: "Row 4: units needed to reach the reorder point, or 0 if stock is fine.", formula: "=IF(C4<D4, D4-C4, 0)", answer: 5 },
    { task: "Row 2: return \"High stock\" if stock is over 100, otherwise \"Normal\".", formula: "=IF(C2>100, \"High stock\", \"Normal\")", answer: "High stock" },
    { task: "Row 5: \"Critical\" if stock is under 10, \"Reorder\" if below the reorder point, otherwise \"OK\".", formula: "=IF(C5<10, \"Critical\", IF(C5<D5, \"Reorder\", \"OK\"))", answer: "Critical" },
  ],
  "iferror": [
    { task: "Diaz (row 5): sales divided by target, or \"No target set\" on an error.", formula: "=IFERROR(C5/D5, \"No target set\")", answer: 1.1377777777777778 },
    { task: "Chen (row 4): the same calculation. Chen has no target.", formula: "=IFERROR(C4/D4, \"No target set\")", answer: "No target set" },
    { task: "Look up Gray's sales with VLOOKUP, or show \"Not on the team\".", formula: "=IFERROR(VLOOKUP(\"Gray\", A2:C7, 3, FALSE), \"Not on the team\")", answer: "Not on the team" },
    { task: "Look up Evans's sales the same way.", formula: "=IFERROR(VLOOKUP(\"Evans\", A2:C7, 3, FALSE), \"Not on the team\")", answer: 19800 },
  ],
  "ifs": [
    { task: "Ageing bucket for INV-203 (row 4): Current, 1-30 days, 31-60 days, 61-90 days or 90+ days.", formula: "=IFS(C4=0, \"Current\", C4<=30, \"1-30 days\", C4<=60, \"31-60 days\", C4<=90, \"61-90 days\", TRUE, \"90+ days\")", answer: "31-60 days" },
    { task: "The same ageing bucket for INV-206 (row 7).", formula: "=IFS(C7=0, \"Current\", C7<=30, \"1-30 days\", C7<=60, \"31-60 days\", C7<=90, \"61-90 days\", TRUE, \"90+ days\")", answer: "1-30 days" },
    { task: "Action for INV-204 (row 5): over 90 \"Legal\", over 60 \"Final notice\", over 30 \"Reminder\", else \"None\".", formula: "=IFS(C5>90, \"Legal\", C5>60, \"Final notice\", C5>30, \"Reminder\", TRUE, \"None\")", answer: "Final notice" },
    { task: "Size of INV-206 (row 7): over 15,000 \"High\", over 5,000 \"Medium\", else \"Low\".", formula: "=IFS(D7>15000, \"High\", D7>5000, \"Medium\", TRUE, \"Low\")", answer: "Low" },
  ],
  "index": [
    { task: "The 5th price in the price column.", formula: "=INDEX(C2:C7, 5)", answer: 112.4 },
    { task: "The stock figure in row 2 of the table, column 4.", formula: "=INDEX(A2:D7, 2, 4)", answer: 62 },
    { task: "The product name for SKU-114, using INDEX with MATCH.", formula: "=INDEX(B2:B7, MATCH(\"SKU-114\", A2:A7, 0))", answer: "Cable" },
    { task: "The stock for Adapter, using INDEX with MATCH.", formula: "=INDEX(D2:D7, MATCH(\"Adapter\", B2:B7, 0))", answer: 54 },
  ],
  "left": [
    { task: "The first 3 characters of the code in row 5.", formula: "=LEFT(A5, 3)", answer: "FIX" },
    { task: "The first 7 characters of the code in row 4.", formula: "=LEFT(A4, 7)", answer: "CON-114" },
    { task: "The first word of the description in row 5.", formula: "=LEFT(B5, FIND(\" \", B5) - 1)", answer: "Hex" },
    { task: "Everything before the first hyphen in row 7, using FIND.", formula: "=LEFT(A7, FIND(\"-\", A7) - 1)", answer: "RAW" },
  ],
  "len": [
    { task: "How many characters are in the SKU in row 4?", formula: "=LEN(A4)", answer: 9 },
    { task: "How many characters are in the description in row 5?", formula: "=LEN(B5)", answer: 9 },
    { task: "How many extra spaces does the supplier in row 4 have?", formula: "=LEN(C4) - LEN(TRIM(C4))", answer: 1 },
    { task: "How many characters are in the row 3 description once every space is removed?", formula: "=LEN(SUBSTITUTE(B3, \" \", \"\"))", answer: 12 },
  ],
  "match": [
    { task: "Position of SKU-114 in the SKU column.", formula: "=MATCH(\"SKU-114\", A2:A7, 0)", answer: 3 },
    { task: "Position of Housing in the product column.", formula: "=MATCH(\"Housing\", B2:B7, 0)", answer: 4 },
    { task: "Position of the price 19.9 in the price column.", formula: "=MATCH(19.9, C2:C7, 0)", answer: 6 },
    { task: "Price of Sensor, using INDEX with MATCH.", formula: "=INDEX(C2:C7, MATCH(\"Sensor\", B2:B7, 0))", answer: 112.4 },
  ],
  "mid": [
    { task: "The 4-digit number from the SKU in row 5.", formula: "=MID(A5, 4, 4)", answer: "2211" },
    { task: "The last letter of the SKU in row 7 (it is the 9th character).", formula: "=MID(A7, 9, 1)", answer: "C" },
    { task: "The first two letters of the SKU in row 6.", formula: "=MID(A6, 1, 2)", answer: "WM" },
    { task: "The text after the comma in the row 5 description.", formula: "=MID(B5, FIND(\",\", B5) + 2, 20)", answer: "2m" },
  ],
  "networkdays": [
    { task: "Working days for JOB-404 (row 5).", formula: "=NETWORKDAYS(B5, C5)", answer: 11 },
    { task: "Working days for JOB-406 (row 7).", formula: "=NETWORKDAYS(B7, C7)", answer: 1 },
    { task: "Calendar days between received and completed for JOB-405 (row 6).", formula: "=C6 - B6", answer: 14 },
    { task: "Weekend days inside JOB-405, counting both the start and end dates.", formula: "=(C6 - B6 + 1) - NETWORKDAYS(B6, C6)", answer: 4 },
  ],
  "round": [
    { task: "Unit price in row 5, rounded to 2 decimals.", formula: "=ROUND(C5, 2)", answer: 47 },
    { task: "Line total for Sensor (row 6), rounded to 2 decimals.", formula: "=ROUND(B6 * C6, 2)", answer: 224.81 },
    { task: "Tax on the Widget line (row 2): quantity x price x tax rate, to 2 decimals.", formula: "=ROUND(B2 * C2 * D2, 2)", answer: 30.01 },
    { task: "Line total for Adapter (row 7), rounded to the nearest 10.", formula: "=ROUND(B7 * C7, -1)", answer: 180 },
  ],
  "sort": [
    { task: "List the regions sorted Z to A.", formula: "=SORT(B2:B7, 1, -1)", answer: [["South"], ["North"], ["North"], ["North"], ["North"], ["East"]] },
    { task: "Sort the whole table by amount, largest first.", formula: "=SORT(A2:D7, 4, -1)", answer: [["#1044", "North", "Closed", 15250], ["#1041", "North", "Closed", 12400], ["#1043", "North", "Open", 9600], ["#1042", "South", "Open", 8100], ["#1045", "East", "Closed", 7300], ["#1046", "North", "Closed", 4880]] },
    { task: "List the Open amounts, smallest first.", formula: "=SORT(FILTER(D2:D7, C2:C7=\"Open\"))", answer: [[8100], [9600]] },
    { task: "The largest amount, as the first item of a sorted list.", formula: "=INDEX(SORT(D2:D7, 1, -1), 1)", answer: 15250 },
  ],
  "substitute": [
    { task: "Remove every slash from the reference in row 3.", formula: "=SUBSTITUTE(A3, \"/\", \"\")", answer: "REF20260042" },
    { task: "Change \"region\" to \"area\" in the row 5 description.", formula: "=SUBSTITUTE(B5, \"region\", \"area\")", answer: "Sales - North area" },
    { task: "The account code in row 5 without \"AC-\".", formula: "=SUBSTITUTE(D5, \"AC-\", \"\")", answer: "4000" },
    { task: "Count the slashes in the reference in row 2.", formula: "=LEN(A2) - LEN(SUBSTITUTE(A2, \"/\", \"\"))", answer: 2 },
  ],
  "sumif": [
    { task: "Total sales for the South region.", formula: "=SUMIF(B2:B7, \"South\", D2:D7)", answer: 770 },
    { task: "Total Widget sales.", formula: "=SUMIF(C2:C7, \"Widget\", D2:D7)", answer: 3840 },
    { task: "Total of the amounts under 1,000.", formula: "=SUMIF(D2:D7, \"<1000\")", answer: 2540 },
    { task: "Total sales for Adams.", formula: "=SUMIF(A2:A7, \"Adams\", D2:D7)", answer: 1980 },
  ],
  "sumifs": [
    { task: "Total of the Open orders.", formula: "=SUMIFS(D2:D7, C2:C7, \"Open\")", answer: 17700 },
    { task: "Total of North orders that are Open.", formula: "=SUMIFS(D2:D7, B2:B7, \"North\", C2:C7, \"Open\")", answer: 9600 },
    { task: "Total of Closed orders between 5,000 and 13,000, inclusive.", formula: "=SUMIFS(D2:D7, C2:C7, \"Closed\", D2:D7, \">=5000\", D2:D7, \"<=13000\")", answer: 19700 },
    { task: "Total of orders outside the North region.", formula: "=SUMIFS(D2:D7, B2:B7, \"<>North\")", answer: 15400 },
  ],
  "sumproduct": [
    { task: "Total value (quantity x price) of North lines only.", formula: "=SUMPRODUCT((D2:D7=\"North\") * B2:B7 * C2:C7)", answer: 1011.2 },
    { task: "Total quantity of lines priced over 20.", formula: "=SUMPRODUCT((C2:C7>20) * B2:B7)", answer: 21 },
    { task: "How many lines have a quantity over 10?", formula: "=SUMPRODUCT(--(B2:B7>10))", answer: 4 },
    { task: "Total value of the first three lines only.", formula: "=SUMPRODUCT(B2:B4, C2:C4)", answer: 1024 },
  ],
  "textjoin": [
    { task: "All first names in one cell, separated by \", \".", formula: "=TEXTJOIN(\", \", TRUE, A2:A7)", answer: "Ayesha, James, Mei, Sofia, Omar, Nina" },
    { task: "Row 6: full name, then a comma and the city (Omar Farid, Dubai).", formula: "=TEXTJOIN(\", \", TRUE, A6 & \" \" & B6, C6)", answer: "Omar Farid, Dubai" },
    { task: "All cities in one cell, separated by \" / \".", formula: "=TEXTJOIN(\" / \", TRUE, C2:C7)", answer: "Lahore / Leeds / Singapore / Madrid / Dubai / Sofia" },
    { task: "Row 4: all four fields joined with \" - \".", formula: "=TEXTJOIN(\" - \", TRUE, A4:D4)", answer: "Mei - Chen - Singapore - Singapore" },
  ],
  "trim": [
    { task: "Clean up the customer name in row 6.", formula: "=TRIM(A6)", answer: "Eastvale" },
    { task: "How many spaces does TRIM remove from row 2?", formula: "=LEN(A2) - LEN(TRIM(A2))", answer: 2 },
    { task: "Row 4: the cleaned name followed by the region in brackets.", formula: "=TRIM(A4) & \" (\" & B4 & \")\"", answer: "Castleton Group (North)" },
    { task: "Is the name in row 5 already clean? (TRUE or FALSE)", formula: "=A5=TRIM(A5)", answer: true },
  ],
  "unique": [
    { task: "List the regions once each, sorted Z to A.", formula: "=SORT(UNIQUE(B2:B7), 1, -1)", answer: [["South"], ["North"], ["East"]] },
    { task: "How many different statuses are there?", formula: "=COUNTA(UNIQUE(C2:C7))", answer: 2 },
    { task: "List the regions that have Closed orders, once each.", formula: "=UNIQUE(FILTER(B2:B7, C2:C7=\"Closed\"))", answer: [["North"], ["East"]] },
    { task: "How many regions appear exactly once?", formula: "=COUNTA(UNIQUE(B2:B7, FALSE, TRUE))", answer: 2 },
  ],
  "vlookup": [
    { task: "Product name for SKU-130.", formula: "=VLOOKUP(\"SKU-130\", A2:D7, 2, FALSE)", answer: "Sensor" },
    { task: "Price of SKU-145.", formula: "=VLOOKUP(\"SKU-145\", A2:D7, 3, FALSE)", answer: 19.9 },
    { task: "Stock of SKU-101.", formula: "=VLOOKUP(\"SKU-101\", A2:D7, 4, FALSE)", answer: 140 },
    { task: "Stock of SKU-500, or \"Not in catalogue\" if it is missing.", formula: "=IFERROR(VLOOKUP(\"SKU-500\", A2:D7, 4, FALSE), \"Not in catalogue\")", answer: "Not in catalogue" },
  ],
  "weekday": [
    { task: "Day number for SH-02 (row 3), with Monday as 1.", formula: "=WEEKDAY(B3, 2)", answer: 2 },
    { task: "Is SH-06 (row 7) on a weekend? Return \"Weekend\" or \"Weekday\".", formula: "=IF(WEEKDAY(B7, 2) > 5, \"Weekend\", \"Weekday\")", answer: "Weekend" },
    { task: "Day number for SH-04 (row 5), with Sunday as 1.", formula: "=WEEKDAY(B5)", answer: 1 },
    { task: "Total hours worked on weekend shifts.", formula: "=SUMPRODUCT((WEEKDAY(B2:B7, 2) > 5) * D2:D7)", answer: 20.5 },
  ],
  "xlookup": [
    { task: "Product name for SKU-122.", formula: "=XLOOKUP(\"SKU-122\", A2:A7, B2:B7)", answer: "Housing" },
    { task: "Stock of Sensor, looking up by product name.", formula: "=XLOOKUP(\"Sensor\", B2:B7, D2:D7)", answer: 31 },
    { task: "Price of SKU-200, or \"Not found\" if it is missing.", formula: "=XLOOKUP(\"SKU-200\", A2:A7, C2:C7, \"Not found\")", answer: "Not found" },
    { task: "Product, price and stock for SKU-108 in one formula.", formula: "=XLOOKUP(\"SKU-108\", A2:A7, B2:D7)", answer: [["Bracket", 8.75, 62]] },
  ],
};
