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
