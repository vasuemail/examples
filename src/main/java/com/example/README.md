# Interest Consolidator

## Windows .exe
Option A (on a Windows PC with JDK 17+ and Maven): double-click/run `build-windows.bat`.
  Output: dist\InterestConsolidator\InterestConsolidator.exe (bundles its own Java; share the whole folder, zipped).
Option B (no tools needed locally): push this project to GitHub, open Actions > "Build Windows exe" > Run workflow,
  then download the `InterestConsolidator-windows` artifact.

Double-click the exe: pick the PDFs, pick where to save the .xlsx, done.

## Command line (any OS)
    mvn clean package
    java -jar target/interest-consolidator-1.1.jar combined.xlsx a.pdf b.pdf   (or a folder of PDFs)

## Password-protected PDFs
    java -jar target/interest-consolidator-1.1.jar "C:\pdfs" --password MYPASS
    java -jar target/interest-consolidator-1.1.jar "C:\pdfs" --passwords-file C:\secret\pw.txt

* `--password` can be repeated; every protected PDF is tried against all given passwords.
* A password file has one password per line, or `statement1.pdf=password` for a single file.
  Lines starting with # are ignored. A `passwords.txt` inside the PDF folder is picked up automatically.
* If no password works, you are asked for it (terminal prompt, or a dialog in the exe). Cancel skips the file.
* Skipped files are listed on a "Skipped Files" sheet and in the log; their data is NOT in the totals.

## Troubleshooting empty output
Add `--dump-text` to save the text the program extracts from every PDF to
`%TEMP%\<pdfname>.extracted.txt` (done automatically for any PDF where nothing was recognised).

## Two PDF layouts (v1.8)
Layout 1: ACCOUNT NUMBER / INTEREST PAID / TDS DEDUCTED, holder after "Account holder name:".
Layout 2: ACCOUNT NUMBER, BR.CODE, A/C DESC, BALANCE AS ON, INTEREST PAID, INTEREST ACCRUAL, TOTAL TAX DEDUCTED,
OVERHEAD TAX DEDUCTED, CURRENCY; holder = the four words after "A/CS in the name of".
  interest = INTEREST PAID + INTEREST ACCRUAL      TDS = TOTAL TAX + OVERHEAD TAX
The layout is detected automatically per PDF. The bank label is the text before the first "_" in the file name
(BOI_xxx.pdf -> BOI); otherwise "Bank 1" / "Bank 2".

## Same person, different spelling in different banks
Put a `holder-aliases.txt` in the PDF folder (or use `--aliases FILE`), one line per name:
    NAME AS IN BANK 2 PDF=NAME AS IN BANK 1 PDF

## Workbook sheets
* **All Banks - Totals** - per holder across all banks (same name = summed), with per-bank columns.
* **All Banks - By Holder** - accounts listed under each holder with a TOTAL row per holder.
* **All Banks - Accounts** - every unique account once.
* The same three sheets again for each bank (e.g. **BOI - Totals**), when more than one bank is present.
* **Skipped Files** - only present if some PDFs could not be read.
