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
