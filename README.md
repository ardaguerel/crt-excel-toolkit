# CRT Excel Toolkit

**Excel VBA macros for clinical research sites:** clean hospital-system exports, check service breakdowns against contract price lists, find and de-identify personal data before files are shared, and combine monthly exports into one table.

23 macros in 5 plain-text VBA modules. No add-ins, no references to tick, no internet connection: nothing is sent anywhere.

> Built for the everyday Excel work of a clinical trial site: billing reconciliation, sponsor and CRO invoicing, budget negotiations and KVKK/GDPR-safe data sharing. Turkish column names and number formats (1.234,56 / 15.01.2026) are supported out of the box; English exports work too.

---

## Contents

| Module | Macros |
|---|---|
| `modCRTCore.bas` | Shared helpers used by all macros (required, no macros of its own) |
| `modCRTClean.bas` | Trim & normalise, slim table, column profiles, unmerge, fill down, move rows by colour, duplicates |
| `modCRTPII.bas` | Personal-data scan, mask / pseudonymise, before-you-send checklist, clean copy, initials |
| `modCRTCheck.bas` | Contract check, quick summary, compare sheets, currency column, split by column |
| `modCRTCombine.bas` | Import sheets from files, combine a folder, append sheets into one |

---

## Install

1. Download the latest release zip (or **Code → Download ZIP**) and unzip it.
2. In Excel, create your Personal Macro Workbook if you do not have one:
   **View → Macros → Record Macro → Store macro in: Personal Macro Workbook → OK**, then **Stop Recording**.
3. Press **Alt+F11**, select **VBAProject (PERSONAL.XLSB)**.
4. **File → Import File…** and import all five `.bas` files from `src/`.
5. **Debug → Compile VBAProject**, then save (**Ctrl+S**).

Run any macro with **Alt+F8**. To get one-click buttons: **File → Options → Quick Access Toolbar → Choose commands from: Macros**.

To update a module later: remove the old one in the VBA editor, import the new file, compile, save.

> If all the code appears on one line after importing, the file lost its Windows line endings. Use the release zip, or open the file in Notepad++ and convert to CRLF.

---

## How the macros behave

- **Nothing changes without a preview.** Every macro shows what it will do and asks Yes / No first.
- **Automatic backups.** Before a change, the sheet is copied to a separate *unsaved* backup workbook. Its first sheet, `CRT Backup Log`, records every run. Your own file never gets extra sheets.
- **Results go to new sheets.** Checks and summaries never overwrite source data.
- **Codes stay codes.** Values such as `007`, `1.250` or `15.01` are kept as text where Excel would misread them, and ID/code columns are never converted to numbers.
- **Forgiving matching.** Headers and service names are matched regardless of case, extra spaces, punctuation and Turkish letters (`Islem Adi` = `İŞLEM  ADI`).
- **Click anywhere.** When a macro asks you to click a cell or header, you can click on another sheet or in another open workbook.

---

## Macros

### Clean-up (`modCRTClean`)

| Macro | What it does | Typical use |
|---|---|---|
| `CRT_TrimNormalise` | Removes stray, double and non-breaking spaces, tabs and line breaks; empties `NULL` cells; converts text numbers (`1.234,56`, `1,234.56`) and text dates (`15.01.2026`, `2026-01-15 10:30`) into real values when ≥ 90 % of a column converts cleanly. Code/ID columns are left alone. Shows a per-column preview first. | A fresh SQL export will not sum, sort or match in a lookup. |
| `CRT_SlimTable` | Finds empty columns, columns with one value on every row, empty rows and a totals row. *Yes* removes all, *No* removes only empty ones. | A 70-column export where half the columns are empty. |
| `CRT_SaveColumnProfile` | Remembers which columns you kept, and their order, under a name. | You clean the same monthly export every month. |
| `CRT_ApplyColumnProfile` | Applies a saved profile to a new file: keeps those columns by header name, in that order, and reports any that are missing. Profiles are text files in `%APPDATA%\CRT Profiles`. | One click instead of deleting the same 40 columns again. |
| `CRT_UnmergeAndFill` | Unmerges cells in the selection or sheet; optionally repeats the value in every cell. | Merged cells block sorting and filtering. |
| `CRT_FillDownBlanks` | Fills empty cells in the chosen columns from the cell above. | A grouped report shows the date or patient number only on the first line of each group. |
| `CRT_MoveRowsByColour` | Moves every row with the clicked cell's fill colour to a `Removed rows` sheet (with source and date), then deletes them from the table. | You marked lines to exclude (standard of care, already invoiced) and want them out but on record. |
| `CRT_HighlightDuplicates` | Marks lines repeated on chosen key columns (default: patient + date + service; dates compared by day) and adds a `Duplicate check` column. Deletes nothing. | Checking for double charges before invoicing a sponsor. |
| `CRT_ClearHighlights` | Removes those marks and the column. | Sending the sheet out clean. |

### Personal data (`modCRTPII`)

| Macro | What it does | Typical use |
|---|---|---|
| `CRT_ScanPII` | Scans one or all sheets (including hidden sheets, rows and columns), colours findings lilac and lists them on a `PII Report` sheet with **masked previews only**. Detects Turkish national ID numbers (TCKN, checksum-verified), phone numbers, e-mails and Turkish IBANs (checksum-verified), also inside free text; patient and staff names, record/protocol numbers, birth dates, addresses and ages by column header; `Name : value` blocks above tables; cell notes, page headers/footers and file properties. Money columns are ignored. | Before any file leaves the site: to a sponsor, CRO, monitor or auditor. |
| `CRT_ActOnPII` | For report rows marked `x`: **1** clear, **2** mask (`*********46`, birth dates → year, ages → 40-49), **3** initials for names, **4** pseudonymise with stable codes (`PT-0001`, `ST-0001`, `RN-0001` …), with the key in a separate unsaved workbook. Skips cells that changed since the scan, then restores colours. | Line-level data for a monitor or auditor without identities. |
| `CRT_ClearPIIHighlights` | Restores the original cell colours; keeps the report. | You only wanted to look. |
| `CRT_BeforeYouSend` | Checklist in a new workbook: hidden/very hidden sheets, hidden rows and columns, filters, notes, header/footer text, pivot tables (which keep a copy of their source data), pictures, named ranges, links to other files, author/company properties, VBA code, and a personal-data count. Changes nothing. | The last step before attaching a workbook to an e-mail. |
| `CRT_CleanCopy` | New workbook with only visible sheets, rows and columns, values only, widths and number formats kept; no notes, names, links, pivots, pictures or macros. Offers a PII scan of the copy. | Your working file has helper sheets and formulas pointing to internal files. |
| `CRT_NamesToInitials` | Converts selected names to initials, keeping titles (`Uzm. Dr. Elif Su` → `Uzm. Dr. E.S.`). | A delegation or workload table for a presentation. |

> The scan is an aid, not a guarantee: a name typed into a free-text column with an unusual header can be missed. Pseudonymised data remains personal data under KVKK/GDPR while the key exists. Keep the key apart from the shared file.

### Checks and summaries (`modCRTCheck`)

| Macro | What it does | Typical use |
|---|---|---|
| `CRT_ContractCheck` | Start on the service breakdown, then click any cell of the price list (contract budget, tariff; may be in another workbook). Columns are detected and shown for confirmation. Optional exchange rate (TL ÷ rate). Each line is matched by service name, then SUT code, and gets a status: *OK*, *Billed above list*, *Billed below list*, *Not in price list*, *Zero amount*. Repeats (same patient, day, service) are flagged. Writes `Contract check`, `Not in price list` and `Price differences` sheets. 0.5 % tolerance. | Monthly invoice reconciliation; evidence for adding missing procedures in a budget amendment. |
| `CRT_QuickSummary` | Lines, sum, average, min, max per group (one or two group columns; dates by month), largest first, with a total row. A trailing totals row in the source is left out. | "How much did we bill per service / patient / month?" |
| `CRT_CompareSheets` | Compares two versions of a table on a key column (one to three columns), matching other columns by header name: rows only in the first, only in the second, and every changed value. | A revised tariff or sponsor budget: what exactly changed? |
| `CRT_CurrencyColumn` | Inserts a converted column next to an amount column: × rate, ÷ rate, or each row's rate by date from a rates table (latest rate on or before the date). | Converting a TL breakdown into the contract currency. |
| `CRT_SplitByColumn` | One new sheet, or one saved `.xlsx` file, per value of a column, with header and formats. | One export covering several studies or sites. |

The column names `CRT_ContractCheck` looks for are constants at the top of `modCRTCheck.bas` (`COL_SERVICE`, `COL_PRICE` …). Add your own system's header names there.

### Combining (`modCRTCombine`)

| Macro | What it does | Typical use |
|---|---|---|
| `CRT_ImportSheetsFromFiles` | Run in the workbook to fill; pick files; every visible sheet is copied in with formatting as `File - Sheet`. Open files are reused, others opened read-only. Warns about leftover external links. | Collecting monthly breakdowns of one study. |
| `CRT_CombineFolder` | Same for every Excel/CSV file in a folder, into a new workbook; optionally stacks them into one sheet. | Twelve monthly exports → one table. |
| `CRT_AppendSheetsToOne` | Stacks all sheets into `Combined` with one header and no gaps. Columns are matched by header name, so a different order or an extra column does not shift data. Adds a `Source sheet` column. | One table for a pivot or `CRT_ContractCheck`. |

---

## Typical workflows

**Monthly invoice check**
`CRT_CombineFolder` → `CRT_TrimNormalise` → `CRT_SlimTable` or `CRT_ApplyColumnProfile` → `CRT_ContractCheck` → `CRT_HighlightDuplicates`

**Budget or tariff revision**
`CRT_CompareSheets` (old vs new, key = service code or SUT code)

**Sharing a file outside the site**
`CRT_CleanCopy` → `CRT_ScanPII` → `CRT_ActOnPII` → `CRT_BeforeYouSend` → send the copy

---

## Settings

| Module | Constant | Meaning |
|---|---|---|
| `modCRTCore` | `CRT_MAKE_BACKUP` | Backup before every change (default `True`) |
| `modCRTCore` | `CRT_DOT_IS_DECIMAL` | How an ambiguous `1.250` is read |
| `modCRTCheck` | `TOLERANCE_PCT` | Price tolerance (`0.005` = 0.5 %) |
| `modCRTCheck` | `COL_*` | Header names used to find columns |
| `modCRTCombine` | `INCLUDE_HIDDEN`, `PREFIX_FILE_NAME`, `HEADER_ROW`, `ADD_SOURCE_COL`, `SKIP_BLANK_ROWS` | Combining options |

---

## Türkçe özet

Klinik araştırma birimleri için Excel VBA makroları: hastane sistemi dökümlerini temizleme, hizmet dökümünü sözleşme fiyat listesiyle karşılaştırma, dosya paylaşılmadan önce kişisel verileri (TCKN, telefon, e-posta, IBAN, hasta/personel adları) bulma ve maskeleme veya takma adlandırma, aylık dökümleri tek tabloda birleştirme. Kurulum için `src/` klasöründeki beş `.bas` dosyasını PERSONAL.XLSB'ye içe aktarın. Her makro değişiklikten önce özet gösterir ve sayfanın yedeğini ayrı, kaydedilmemiş bir çalışma kitabına alır.

---

## Disclaimer

Use on copies first. The macros make backups, but you are responsible for checking results before relying on them, especially for invoicing and data protection decisions. `CRT_ContractCheck` compares unit prices only; it does not interpret contract terms.

## Licence

MIT. See [LICENSE](LICENSE).

## Author

Arda Gürel, clinical research specialist. [Online CV](https://ardaguerel.github.io/CV/) · [LinkedIn](https://www.linkedin.com/in/ardagurel)
