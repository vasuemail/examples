@echo off
REM Builds a self-contained Windows app (includes its own Java runtime).
REM Requirements on this PC: JDK 17+ (with jpackage) and Maven, both on PATH.
setlocal

call mvn -q clean package || (echo Maven build failed & exit /b 1)

if exist dist rmdir /s /q dist
if exist stage rmdir /s /q stage
mkdir stage
copy target\interest-consolidator-1.1.jar stage\ >nul

jpackage --type app-image ^
  --name InterestConsolidator ^
  --win-console ^
  --input stage ^
  --main-jar interest-consolidator-1.1.jar ^
  --main-class com.example.InterestConsolidator ^
  --add-modules java.base,java.desktop,java.logging,java.xml,java.naming,java.sql,java.management,jdk.unsupported ^
  --java-options "-Xmx1g" ^
  --dest dist || (echo jpackage failed & exit /b 1)

echo.
echo Done. Run dist\InterestConsolidator\InterestConsolidator.exe
echo Zip the whole dist\InterestConsolidator folder to share it.
