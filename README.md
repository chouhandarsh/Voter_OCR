# Hindi voter PDF to Excel

## Chunavwala Converter interface

Open the local app with:

```powershell
cd D:\new_ocr
powershell -ExecutionPolicy Bypass -File .\start_chunavwala.ps1
```

After an update, open **Start Chunavwala.bat** again (or run the command above). It restarts an
app that is still running the old version, unless a conversion or fix is in progress. The page
shows a notice until then, because the old version cannot save every edit.

Visit **http://127.0.0.1:8765**. Choose a folder (including subfolders), select
**Direct** or **OCR**, and click **Convert folder**. The app creates one merged
workbook with the existing 18 columns. An optional XLSX/CSV template preserves a
different ordering of these same columns. English transliterations can be disabled.

The **Cover details** sheet has one row per source PDF. It includes the voter-sheet
row range, roll and revision details, constituencies, sections, locality and
polling-station fields, printed serial range, and extracted first-page text.
Printed and converted counts appear side by side for male, female, third gender,
and total voters. The completion screen checks each PDF separately and shows
the differing counts or a warning if the printed table cannot be read.
Image-only cover pages have no extractable text. A partial CLI run marks the
full-roll count check as unchecked.

Files are copied to this computer's `outputs/chunavwala/<name>/inputs/` folder.
Outputs are `Chunavwala_Combined.xlsx` and `conversion_report.zip` in the same job
folder. Download buttons appear when the workbook is ready. Use **Select folder**
beside them to save directly into a folder of your choice. The app remembers it
for later conversions and numbers repeated filenames instead of overwriting them.
**Use browser downloads** restores normal downloads. The ZIP contains a
summary mapping each source PDF to Excel row ranges, per-PDF audits, and review
CSVs. The interface shows the exact output folder. Keep the app running during
conversion; refreshing the browser reconnects to the most recent job.

The **Conversion log** opens during the run. It shows each PDF as it starts,
the extracted row count, validation results, and any failure reason. The progress
panel also shows elapsed time and the current page. **Download full log** saves
the complete history for that batch.

The file list shows failure and validation reasons next to the affected PDFs.
Use **Download conversion issues CSV** to find the source PDF, physical page,
card position, serial number, field, and reason when available. The CSV is
available even if Excel export fails. A missing serial with no page or card means
the app found a gap in the cover's printed range and could not locate that record.

Only one batch processes at a time to keep GPU use bounded. A batch supports up
to 2,000 PDFs / 4 GB of uploads; the merged sheet must fit Excel's 1,048,575 data
row limit. Memory requirements grow with the merged workbook size. Use smaller
batches for very large rolls. The PDF layout limits described below still apply.

**Reading speed** applies to Direct mode. **Fast** reads 4 PDFs at once and **Normal** reads
one at a time; the Excel and reports are the same. If a reading process stops, for example
because memory ran out, the conversion continues with one PDF at a time. Writing and
checking the Excel at the end takes the same time in both. The number is `FAST_WORKERS`
in `chunavwala_worker.py`.

Unreadable PDFs are listed as failed. If other PDFs succeed, a partial workbook
is available with a visible warning and a report of excluded sources. OCR startup
failure stops the batch; it never substitutes a direct-text result for OCR.
Cancelling a running conversion terminates that job. A new run starts from the
selected folder; web batch jobs do not yet resume mid-PDF after a server restart.

The interface binds to localhost only and uses your installed Python/GPU pipeline.
It does not publish voter data or upload PDFs to an external service. The launcher
starts the server in the background and opens your default browser. Initial
interface dependencies are in `requirements-web.txt`.

### Name of the saved folder

**Save with this name** starts as the name of your PDF folder and can be changed before or
after the conversion. The folder under `outputs/chunavwala/` gets this name, and downloads
are named after it, such as `AC 310.xlsx` and `AC 310_fixed.xlsx`. When a save folder is
selected, the files go into a new folder with this name inside it. If the name is already
used, a number is added and nothing is overwritten. While a conversion or fix is running, or
a file is open in Excel, the folder cannot be renamed; it gets the new name after the next
step or the next time the app starts.

### Compare with an MDB and fix wrong words

After a conversion, the **Compare and fix** panel corrects the Excel in four steps:

1. **Compare with MDB**: choose the MDB of the same constituency. Voters are matched by
   EPIC number. The MDB is opened read-only.
2. Review the **Conversion mistakes**: damaged PDF text such as a false space inside a word,
   repeated letters or signs, or र read as ऋ. Clear ones are already ticked. Type over a
   correct word to change it; the edit is saved in the dictionary at once. Words that the
   MDB only spells differently are not listed, because the newer roll may be right.
3. **Apply changes** saves the ticked words in the dictionary, corrects the Excel with every
   word in the dictionary, and then makes the English text from the corrected Hindi.
   If the MDB has a phone number for a voter with the same EPIC number, it is added to the
   empty `MobileNo` column.
4. **Download corrected Excel**, and **Download list of changes** to see every changed cell.

**Voter to check**, beside each conversion mistake and each dictionary word, shows where to find
a voter who has the word: the voter ID (EPIC), part, PDF page and serial number. **Show all**
lists the other voters too (the first 1,000), with the father or husband, house, age and PDF
file name.

- **Open PDF page** opens the PDF at that page. It uses the copy kept in the conversion's
  `inputs` folder, so it is not shown if that folder was cleared.
- **Open in MDB** shows your Excel and the MDB side by side, then every column of the MDB
  record. **Open a voter in the MDB** does the same for any voter ID. It reads the MDB file each
  time, so the file must stay where it was when it was compared. Microsoft Access is not needed.

The links work only on this computer while the app is running. The voter details are prepared
during the comparison, or once when an earlier conversion is opened, and are kept in
`voters.sqlite` in the job folder (about 50 MB for 330,000 voters).

The original Excel is never changed. **Apply changes** also works without a comparison or
with an empty dictionary, so saved corrections and the English address can be used on any
conversion. Applying always starts from the original Excel, so after deleting or editing a
word, apply again.

The corrected Excel has the 18 usual columns and two more at the end, `BoothEng` and
`SectionEng`. Common words are translated (`प्रा0वि0` is `PRIMARY SCHOOL`, `कक्ष सं0-2` is
`ROOM NO. 2`) and place names are written in English letters. The word list is in
`address_english.py`. These columns are derived, not official spellings, and are left out
when English transliterations are turned off for the conversion.

Only whole words are replaced, never part of a longer word. Each correction has a limit:

| Correction | Voters it can change |
|---|---|
| Conversion mistake | Every voter, unless the voter's own MDB record disagrees |
| Conversion mistake that you edited | Every voter, unless the voter's own MDB record has the wrong word |
| Added by hand | Every voter |

Names, relative names, constituency, booth and section are corrected, and English names are
made again from the corrected Hindi. House numbers, ages and voter IDs are never replaced.

Phone numbers are saved as 10 digits, without `+91`. Text that is not an Indian mobile number is
left out, and a number that is already in the Excel is kept. The added numbers are also in the
list of changes. Comparisons made before this feature need **Compare with MDB** once more.

The **Dictionary** section lists, searches, adds, edits and deletes corrections. It is saved in
`dictionary/dictionary.json`, outside the job folders and outside Git. Copy that file to
use the same dictionary on another PC. The state before the last delete is kept beside it
as `dictionary_before_last_delete.json`.

Reading MDB files needs the free 64-bit Microsoft Access Database Engine 2016
Redistributable. The launcher installs the Python packages it needs.

This converter reads the supplied ECI PDF and writes a **new Excel workbook with
the same 18 column names and order** as `AC_S04_151_Merged.xlsx`. The reference
workbook is read only for its schema; its existing Bihar voter records are not
copied into the Uttar Pradesh output.

The main script is `voter_pdf_to_excel.py`. Keep `write_excel.mjs` next to it.
`run_conversion.ps1` already contains the paths provided in this conversation.

## Run on this computer

Open PowerShell and run:

```powershell
cd D:\new_ocr
powershell -ExecutionPolicy Bypass -File .\run_conversion.ps1
```

The execution-policy option applies to this process only. You can also bypass
the launcher and run Python directly:

```powershell
python .\voter_pdf_to_excel.py `
  --pdf "C:\Users\darsh\Downloads\S24_310_001.pdf" `
  --template "C:\Users\darsh\Downloads\AC_S04_151_Merged.xlsx" `
  --output "D:\new_ocr\outputs\voter_conversion\S24_310_001.xlsx" `
  --device gpu:0 --english transliterate
```

Output:

- `outputs/voter_conversion/S24_310_001.xlsx`: exact template columns, one voter per row.
- `outputs/voter_conversion/S24_310_001_audit/audit.json`: original PDF text, both OCR
  readings and model scores, selected values, provenance, missing fields and totals.
- `.../review.csv`: disagreements and other review items; UTF-8 with BOM for Windows Excel.
- `.../page_0003_card_22.png` and other flagged crops: visual evidence for review.
- `.../identity_preview.png` and `metadata_preview.png`: when the optional artifact
  spreadsheet runtime is available.

The script refuses to overwrite the reference workbook or PDF. An existing output
requires `-Overwrite` on the launcher or `--overwrite` on the Python command.
Completed pages are cached in `.ocr_cache`. After an interruption, rerun the same
command; use `--no-resume` to force fresh recognition. Model/configuration and
script changes are separated from diagnostic text-only caches.

## How recognition works

1. Read the Excel header row without loading all 316,430 reference records into cells.
2. Locate the outer voter boxes from PDF drawing coordinates. Keep each person,
   their relative and identifiers inside the same box.
3. Extract IDs, serial numbers and structured facts directly from the PDF text
   layer. Preserve older IDs with forward slashes or backslashes as printed.
   Fields with no source value, including house numbers, stay blank.
4. Render each name, relationship, house and age/gender line at **400 and 600 DPI**.
5. Recognize both versions using **`devanagari_PP-OCRv5_mobile_rec` on the GPU**.
   This is the explicit Hindi/Devanagari model, not a Chinese/English default.
   Using the PDF coordinates avoids needing a detector on this digital source.
6. Keep PDF word spacing when normalized OCR agrees. If names differ, select the
   higher-confidence OCR candidate and retain the disagreement in the audit.
   All replacements of PDF spelling remain reviewable, including two-pass agreement.
   A low-confidence reading keeps an apparently intact PDF name; suspicious PDF
   text may use the best OCR reading, always with a review flag.
7. Preserve directly extracted house, age, gender and relationship category when
   OCR conflicts. Record the conflict for manual review. Never guess phone numbers.
8. Check serial gaps, duplicate IDs, missing fields and independently printed PDF
   totals. Reopen the generated XLSX and compare **every saved value** with the
   extracted records, including Unicode strings and leading zeros.

The fallback for missing fields/scans uses `PP-OCRv5_server_det` plus the same
Devanagari recognizer on a single card. Scanned-card results are marked for review.
The current layout support is axis-aligned, three-column ECI voter-card pages.
Rotated, borderless or substantially different layouts need adaptation. Scanned
cover metadata can be supplied with `--metadata-json`; no metadata is invented.

GPU memory use is bounded by processing one page at a time. Recognition defaults
to a batch size of 16 and retries a smaller batch for recognized GPU memory errors.
The first PaddleOCR import can take a few minutes on Windows.

## Exact column mapping

| Excel header | Meaning/source |
|---|---|
| Page | Physical PDF page, four digits, e.g. `0003` |
| Data | Voter-card position on that page, four digits, e.g. `0022` |
| SerialNo | Printed voter serial number |
| LoksabhaName | Parliamentary constituency from the cover |
| AssemblyName | Assembly constituency from the cover |
| Booth | Polling station number/name and its address from the cover |
| Part | Printed part number, stored as text |
| Section | Section heading above the voter cards |
| Epic | Voter ID, stored as text |
| NirvachakName | Hindi voter name |
| RelativeType | `पिता`, `पति`, `माता`, `अन्य`, or printed guardian category |
| RelativeName | Hindi relative name |
| Age | Age as a number |
| House | House identifier as text; preserves `27`, `०२७/क`, slashes and zeros |
| Gender | Printed gender category |
| MobileNo | Blank: not present in this PDF. The corrected Excel has the number from the MDB (`MOBILE_NO`) when the EPIC number matches |
| NirvachakNameEng | Derived romanization of the selected Hindi voter name |
| RelativeNameEng | Derived romanization of the selected Hindi relative name |

For your example (actual serial **22**, page **3**):

```text
NirvachakName    महिमा चौधरी
RelativeType    पिता
RelativeName    राम केश चौधरी
House           27
Age             26
Gender          महिला
NirvachakNameEng MAHIMA CHAUDHARI
RelativeNameEng  RAM KESH CHAUDHARI
```

English names use a built-in, deterministic ASCII romanization with simplified
vowels and final-schwa removal. They are **derived, not official English spellings**;
for example `CHAUDHARI` and `CHAUDHARY` can refer to the same Hindi name. Internal
schwa deletion and individual spelling preferences are not inferred. Every audit
record identifies these two columns as derived. Use `--english blank` to omit them.

## Encoding and Excel

- Python source, caches and audit JSON are UTF-8; JSON uses `ensure_ascii=False`.
- Text is normalized to Unicode NFC. Devanagari vowel signs and nukta are retained;
  there is no Latin-1 conversion, ASCII encoding or global repeated-letter deletion.
- XML-illegal control characters are removed from cell text. The original PDF is unchanged.
- XLSX stores Unicode natively. It does not have a CSV-style encoding setting.
- Voter IDs, page/card codes, house numbers and part identifiers remain text.
- Output uses Nirmala UI, which supports Hindi on Windows.
- The optional Codex artifact runtime writes XLSX when available. On other machines,
  the Python script uses openpyxl. Both paths reopen and compare the saved values.

## Dependencies / fresh installation

**For Direct mode only** (no GPU needed), install Python 3.11 (64-bit), clone the repository and
double-click `Start Chunavwala.bat`. The first start installs `requirements-web.txt`, which needs
Internet access. If the app cannot start, the window shows the reason.

The rest of this section is for OCR mode.

The installed environment tested in this session has Python 3.11, PaddleOCR 3.7.0,
PaddleX 3.7.2, and GPU PaddlePaddle 3.2.1 with CUDA 12.9. A CUDA tensor operation
passed on the **RTX 5050, 8 GB**. Installed PyTorch is CPU-only; this pipeline uses
Paddle and does not require PyTorch CUDA.

If the existing Python environment works, no setup is necessary. To create an
isolated `.venv` for a fresh installation:

```powershell
powershell -ExecutionPolicy Bypass -File .\setup.ps1
```

The setup script uses the documented Windows CUDA 12.9 Paddle GPU wheel and the
versioned OCR requirements. Downloads require Internet access. Keep CPU and GPU
Paddle distributions out of the same environment. A newer compatible wheel may
be needed if the pinned package is no longer offered by the vendor.

Existing weights at `~/.paddlex/official_models/devanagari_PP-OCRv5_mobile_rec`
are reused when readable. Otherwise PaddleOCR downloads to the project cache.
For a local copy, add:

```powershell
--model-dir "D:\new_ocr\models\devanagari_PP-OCRv5_mobile_rec"
```

The directory must include its configuration and inference weights. Full-card
fallback additionally needs the server detection weights. OCR runs locally;
the PDF and voter records are not uploaded to an OCR service.

## Verification and limitations

On Windows, importing Paddle before PyTorch can cause `WinError 127` in
`torch/lib/shm.dll` because of native-library loading conflicts. The converter
initializes PyTorch first when installed, then PaddleOCR and Paddle. Recognition
still uses Paddle GPU; this does not require installing CUDA PyTorch. Run the
launcher in a fresh Python process after updating the script.

```powershell
python -m unittest discover -s tests -v
```

Tests include the supplied 34-page PDF: **921 unique serials, 503 male and 418
female records**, no lost IDs, and exact parsing of the Mahima Chaudhary example.
Tests also cover legacy IDs, Hindi digits, low-confidence/disagreeing OCR readings,
Unicode handling, partial-page selection and missing/duplicate records.

The agent session could execute GPU tensor operations, but its sandbox denied
reading cached OCR weights and denied model-download sockets. Consequently the
full **neural OCR inference has not been validated in this session**. The parser,
all-record count checks and Excel round-trip were tested separately. Run a sample
page in normal PowerShell before the full GPU conversion:

```powershell
.\run_conversion.ps1 -Pages '3' -Output 'D:\new_ocr\outputs\voter_conversion\sample.xlsx'
```

`--text-only` is for diagnostics: it marks every row `ocr_not_run`. It cannot fix
the PDF's faulty Hindi text layer and must not be treated as verified conversion.

Two resolutions use the **same model**; agreement is not independent validation.
No confidence threshold guarantees exact personal-name spelling. Review flagged
crops, and verify all names visually if exact transcription is required.

Exit codes: `0` = structural checks passed (review items may remain); `1` = runtime
failure; `2` = structural problems, or review items when `--fail-on-review` is set;
`130` = interrupted. Partial page runs are explicitly marked in the audit. If
structural checks fail, an inspectable workbook and audit are still written;
the nonzero exit status prevents silently treating that output as complete.

Official documentation:
- [PaddleOCR recognition API and Devanagari model](https://www.paddleocr.ai/v3.6.0/en/version3.x/module_usage/text_recognition.html)
- [PaddleOCR pipeline API](https://www.paddleocr.ai/latest/en/version3.x/pipeline_usage/OCR.html)
- [Paddle Windows installation](https://github.com/PaddlePaddle/docs/blob/develop/docs/install/pip/windows-pip_en.md)
- [PyMuPDF text coordinates](https://pymupdf.readthedocs.io/en/latest/recipes-text.html)
