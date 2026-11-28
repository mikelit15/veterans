# Veteran Grave Registration Card Processor

These Python tools help records staff turn scanned grave registration cards into an Excel index. The OCR program sends a card to a custom Azure model, cleans fields such as names and service branches, and links the workbook row to a PDF. An operator can use that link to compare the transcription with the card.

## Try a cleaning rule locally

The war and service-branch rules run with Python 3 alone. From the repository root, open a Python session in the rules directory.

```sh
cd microsoftOCR
python
```

```python
from warRule import warRule
from branchRule import branchRule

print(warRule("WWII", ""))
fields = []
branchRule(fields, "USN", "")
print(fields)
```

![Python session showing WWII normalized to World War 2 and USN recorded alongside the standardized branch Navy.](docs/screenshots/cleaning-rules.png)

*The branch rule appends both the original text and the standardized branch to the list. The war rule returns a string.*

## Process a batch at a configured site

The [batch entry point](microsoftOCR/microsoftOCR.py) targets a Windows network share and an existing workbook. The repository contains the processing code. The registration cards, workbook, and trained model come from the operating site.

1. Work on a copy of the site's directory tree and workbook. Configure the share paths used for input and redacted output. The processor expects `Veterans.xlsx`, a `Cemetery` directory with cemetery and letter subfolders, and the corresponding `Cemetery - Redacted` directories. It handles `Jewish` and `Misc` as groups of sub-cemeteries. Keep the original numbering and any paired `a` and `b` filenames.
2. Set `VISION_ENDPOINT` and `VISION_KEY` for an authorized Azure Document Intelligence resource. The code requests custom model `Test2.4n` and looks up fields including `Serial No.`. A replacement model needs matching field names and page geometry.
3. Use a Python environment that supports the source's nested f-strings (Python 3.12 or later). For the batch processor, install its imports with the command below. The optional desktop tools use PyQt6 and `pyqtdarktheme` (`qdarktheme` on import). The duplicate checker also uses pandas and NumPy.

   ```sh
   python -m pip install azure-ai-formrecognizer openpyxl PyPDF2 PyMuPDF opencv-python reportlab Pillow nameparser fuzzywuzzy dateparser
   ```

4. In the `microsoftOCR` directory, call the batch function with a cemetery and letter that exist in the test copy. For example, `python -c "import microsoftOCR as m; m.runMain(False, 'Evergreen', 'W')"` processes the configured Evergreen/W folder. The batch writes workbook rows and adds a **PDF Image** link in column O. It can retry a failing folder repeatedly, so inspect recurring console errors before continuing.
5. Compare each output row and linked PDF with its source. The redaction step masks a region on the first page using OCR coordinates, then appends the original second page. Inspect both pages before releasing a copy.

## Desktop and maintenance tools

- The [OCR desktop interface](microsoftOCR/GUI.py) takes a cemetery and a letter, and provides pause, resume, and stop controls. When using an installed build, press **Stop Code** and allow it to finish before closing. The checked-in GUI calls some processor functions with fewer arguments than their current definitions require, and expects a packaged `_internal/veteranData` directory. Use the batch entry point for a source-based installation.
- The [maintenance interface](utilities/GUI.py) and [batch cleaner](utilities/multiCleaner.py) organize files and update workbook links. Run them on a copy first because they rename or remove files. The [duplicate checker](utilities/duplicates.py) reads workbook fields to identify records for review.
- The [name](microsoftOCR/nameRule.py), [date](microsoftOCR/dateRule.py), [war](microsoftOCR/warRule.py), and [branch](microsoftOCR/branchRule.py) rules can be inspected separately. The [test scripts](testFiles/) and [earlier OCR approaches](prevVersions/) retain examples of the project's development. Validate changes using representative cards approved for testing and review their privacy impact before deployment.
