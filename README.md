# Veteran Grave Registration Card Processor

These Python tools turn scanned veteran grave registration cards into a searchable Excel index. A record keeps its link to the card, so staff can check a name, service branch or date against the scanned entry. The batch processor works through one cemetery and surname initial at a time.

![Python session showing WWII normalized to World War 2 and USN recorded alongside the standardized branch Navy.](docs/screenshots/cleaning-rules.png)

## From a card to an index entry

The [batch processor](microsoftOCR/microsoftOCR.py) sends documents to a custom Azure Document Intelligence model. The model returns named fields and their positions on the page. Local rules interpret the result before it goes into Excel. For example, the branch rule keeps `USN` as the source value and adds `Navy` as its standardized value. The war rule turns `WWII` into `World War 2`. [Branch rule](microsoftOCR/branchRule.py) · [War rule](microsoftOCR/warRule.py) · [Name rule](microsoftOCR/nameRule.py) · [Date rule](microsoftOCR/dateRule.py)

The processor uses OCR coordinates to mask a region on page one and appends the original second page. It writes a **PDF Image** link in column O of `Veterans.xlsx`. Both pages need review before a copy leaves the office.

## Tools and companion programs

The Azure Form Recognizer Python SDK sends a card to the site's `Test2.4n` model. `openpyxl` writes spreadsheet rows and hyperlinks. PyMuPDF and PyPDF2 handle the card pages. A [PyQt6 interface](microsoftOCR/GUI.py) provides cemetery selection and pause, resume and stop controls. Its source calls differ from the current batch function signatures, so the batch entry point is the direct route from a checkout.

The [maintenance interface](utilities/GUI.py) and [batch cleaner](utilities/multiCleaner.py) organize files and update workbook links. The [duplicate checker](utilities/duplicates.py) uses workbook fields to find records for staff review. [Test scripts](testFiles/) and [earlier OCR approaches](prevVersions/) preserve the project's development history.

## Try a rule

From `microsoftOCR`, run `python -c "from warRule import warRule; print(warRule('WWII', ''))"`. This prints `World War 2` without sending a card to Azure. A full batch requires the site workbook, scan directories and an authorized Azure resource with matching model fields. [Batch prerequisites and workbook layout](https://github.com/mikelit15/veterans/blob/d4768f8d630f69916f0ab22754f70cd122439d01/README.md)
