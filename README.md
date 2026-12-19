# Exercise 13: Invoice Processing Automation Using OCR

## Aim
To process an Invoice PDF using **OCR** to extract **Invoice Number**, **Date**, and **Total Amount**, and write them to an Excel file.

## Algorithm
1. Start the workflow.
2. Read the Invoice PDF using `Read PDF with OCR` (Tesseract OCR).
3. Extract Invoice Number, Date, and Total Amount using Regular Expressions.
4. Store the extracted values in a DataTable.
5. Write the DataTable to `InvoiceReport.xlsx`.
6. Stop.

## Procedure
1. Create project `Ex13_InvoiceOCR` and install **UiPath.PDF.Activities** and **UiPath.Excel.Activities**.
2. Add **Read PDF with OCR** with **Tesseract OCR** targeting `"Invoice.pdf"` → output `ocrText`.
3. Extract fields using **Assign** with Regex.
4. Use **Build Data Table** (`InvoiceNumber`, `Date`, `TotalAmount`) and **Add Data Row**.
5. Use **Write Range Workbook** to save to `"InvoiceReport.xlsx"`.
6. Run the workflow.

## Expressions / Code
```vb
invNumber = System.Text.RegularExpressions.Regex.Match(ocrText, "(?<=Invoice\s*No[:\s]*)[A-Z0-9-]+").Value
invDate = System.Text.RegularExpressions.Regex.Match(ocrText, "(?<=Date[:\s]*)\d{2}/\d{2}/\d{4}").Value
totalAmt = System.Text.RegularExpressions.Regex.Match(ocrText, "(?<=Total[:\s]*\$?)\d+[,\d]*\.\d{2}").Value
```

## Output (`InvoiceReport.xlsx`)
| InvoiceNumber | Date | TotalAmount |
| :--- | :--- | :--- |
| INV-2026-045 | 15/11/2026 | 4,500.00 |

## Result
Thus, the invoice PDF was processed using OCR and the extracted details were saved to Excel successfully.
