# Veteran Grave Registration Card Processor

These Python tools turn scanned veteran grave registration cards into a searchable Excel index. A record keeps its link to the card, so staff can check a name, service branch or date against the scanned entry. The batch processor works through one cemetery and surname initial at a time.

![Python session showing WWII normalized to World War 2 and USN recorded alongside the standardized branch Navy.](docs/screenshots/cleaning-rules.png)

## From a card to an index entry

The [batch processor](microsoftOCR/microsoftOCR.py) sends documents to a custom Azure Document Intelligence model. The model returns named fields and their positions on the page. Local rules interpret the result before it goes into Excel. For example, the branch rule keeps `USN` as the source value and adds `Navy` as its standardized value. The war rule turns `WWII` into `World War 2`. [Branch rule](microsoftOCR/branchRule.py) · [War rule](microsoftOCR/warRule.py) · [Name rule](microsoftOCR/nameRule.py) · [Date rule](microsoftOCR/dateRule.py)

The processor uses OCR coordinates to mask a region on page one and appends the original second page. It writes a **PDF Image** link in column O of `Veterans.xlsx`. Staff can follow that link and inspect both pages before releasing a copy.

## How paired cards become one row

A source card can have a numbered filename on its own or belong to an `a`/`b` pair. The batch uses the cemetery, initial and file numbering to associate the scan with a workbook row. For paired cards, it reads both versions and compares corresponding fields. The merge keeps whichever value has the longer string representation. Blank fields on one card can therefore be filled from the other, but a longer transcription error can also win. The program combines the paired PDFs and points the row to the combined redacted copy.

The model extracts named areas for the veteran, next of kin, birth, death, burial, cemetery, war record and service branch. The name rule strips parenthetical text and handles suffixes and common multipart surname prefixes. Date rules distinguish full dates from year-only information. The redaction code uses the serial-number or name position to locate the mask, draws a filled rectangle on the first-page image with OpenCV, and rebuilds the PDF before attaching the original second page. The masking coordinates depend on the card layout. [Extraction, merge and redaction](microsoftOCR/microsoftOCR.py)

## A merge that needs a reader

Suppose one card yields `Brook, Alec` and its companion yields `Brooke, Alex`. The second card fills in a missing service field. Running those two sets of invented fields through the workbook writer produced record 41, with surname **Brooke** and given name **Alec**. The longer surname came from the second reading. The given names had equal lengths, so the first reading won. The writer made that decision independently in each column. No single source card contained the final name.

![Two invented card readings and the values the project's merge routine actually wrote to the worksheet.](docs/screenshots/paired-card-fields.png)

The row received the ordinary orange merged-record fill. Both readings agreed with the selected cemetery and surname initial, and the supplied years triggered no date warning. A reviewer resolving the given name would still need the images. The color tells them which checks fired. The two readings and the PDF provide the evidence for the spelling. [Merge and highlighting routines](microsoftOCR/microsoftOCR.py)

## What staff review in the workbook

The processor highlights rows that need a closer look. Examples include a missing death year, a cemetery that differs from the folder, a surname that does not agree with the expected initial, or a date adjusted using a war-related rule. Paired records have their own highlighting for merged entries. The source PDF link lets a reviewer resolve conflicting text by reading the original entry.

The duplicate checker works across workbook sheets. It first groups by last name, first name and death year. When every candidate in a group has a birth year, that year must also match. If one birth year is missing, it keeps the group together for review. Its output identifies the sheet and record ID, which lets staff find possible duplicates without deleting either row. [Duplicate criteria](utilities/duplicates.py)

## Tools and companion programs

The Azure Form Recognizer Python SDK sends a card to the site's `Test2.4n` model. `openpyxl` writes spreadsheet rows and hyperlinks. PyMuPDF and PyPDF2 handle the card pages. A [PyQt6 interface](microsoftOCR/GUI.py) provides cemetery selection and pause, resume and stop controls. Its source calls differ from the current batch function signatures, so the batch entry point is the direct route from a checkout.

The [maintenance interface](utilities/GUI.py) and [batch cleaner](utilities/multiCleaner.py) organize files and update workbook links. The [duplicate checker](utilities/duplicates.py) uses workbook fields to find records for staff review. [Test scripts](testFiles/) and [earlier OCR approaches](prevVersions/) preserve the project's development history.

## Try a rule

From `microsoftOCR`, run `python -c "from warRule import warRule; print(warRule('WWII', ''))"`. This prints `World War 2` without sending a card to Azure. A full batch requires the site workbook, scan directories and an authorized Azure resource with matching model fields. [Batch prerequisites and workbook layout](https://github.com/mikelit15/veterans/blob/d4768f8d630f69916f0ab22754f70cd122439d01/README.md)
