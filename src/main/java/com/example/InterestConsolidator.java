package com.example;

import org.apache.pdfbox.Loader;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import javax.swing.*;
import javax.swing.filechooser.FileNameExtensionFilter;

import java.awt.Desktop;
import java.awt.GraphicsEnvironment;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.math.BigDecimal;
import java.nio.file.*;
import java.util.*;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.stream.Stream;

/**
 * Combines "Account Number / Interest Paid / TDS Deducted" tables from many PDFs
 * into a single Excel workbook.
 *
 *  - Each account number appears only once (joint accounts found in several PDFs are merged).
 *  - Each account remembers every holder name it was seen under.
 *  - A second sheet gives totals per account holder.
 *
 * Usage: java -jar interest-consolidator-1.0.jar output.xlsx file1.pdf file2.pdf dir/ ...
 */
public class InterestConsolidator {

    // "Account holder name: John Doe"  (tolerates line breaks inside the label)
    private static final Pattern HOLDER = Pattern.compile(
            "Account\\s+holder\\s+name\\s*:\\s*([^\\r\\n]*)(?:\\R\\s*([^\\r\\n]+))?",
            Pattern.CASE_INSENSITIVE);

    // <account no> <interest> <tds>   e.g.  "50100123456789  1,234.50  123.00"
    private static final Pattern ROW = Pattern.compile(
            "^\\s*(\\S+)\\s+(?:Rs\\.?|INR|₹)?\\s*(-?[\\d,]+(?:\\.\\d+)?)\\s+(?:Rs\\.?|INR|₹)?\\s*(-?[\\d,]+(?:\\.\\d+)?)\\s*$",
            Pattern.CASE_INSENSITIVE);

    static class Account {
        final String number;
        final BigDecimal interest;
        final BigDecimal tds;
        final Set<String> holders = new LinkedHashSet<>();
        final Set<String> sources = new LinkedHashSet<>();

        Account(String number, BigDecimal interest, BigDecimal tds) {
            this.number = number;
            this.interest = interest;
            this.tds = tds;
        }
    }

    static class HolderTotal {
        int accounts;
        BigDecimal interest = BigDecimal.ZERO;
        BigDecimal tds = BigDecimal.ZERO;
    }

    static final String VERSION = "1.1";

    /** Sends everything written to it to two streams (console + in-memory buffer). */
    static class Tee extends java.io.OutputStream {
        private final java.io.OutputStream a, b;
        Tee(java.io.OutputStream a, java.io.OutputStream b) { this.a = a; this.b = b; }
        @Override public void write(int x) throws IOException { a.write(x); b.write(x); }
        @Override public void write(byte[] buf, int off, int len) throws IOException {
            a.write(buf, off, len); b.write(buf, off, len);
        }
        @Override public void flush() throws IOException { a.flush(); b.flush(); }
    }

    public static void main(String[] args) throws Exception {
        // Double-clicked (no arguments) -> simple graphical mode
        if (args.length == 0) {
            if (!GraphicsEnvironment.isHeadless()) {
                runGui();
            } else {
                System.err.println("Usage: java -jar interest-consolidator.jar [output.xlsx] <pdf-or-folder>...");
                System.exit(1);
            }
            return;
        }

        boolean noConsole = System.console() == null && !GraphicsEnvironment.isHeadless();
        java.io.ByteArrayOutputStream buf = new java.io.ByteArrayOutputStream();
        java.io.PrintStream oldOut = System.out, oldErr = System.err;
        System.setOut(new java.io.PrintStream(new Tee(oldOut, buf), true, "UTF-8"));
        System.setErr(new java.io.PrintStream(new Tee(oldErr, buf), true, "UTF-8"));
        Path logFile = Paths.get(System.getProperty("java.io.tmpdir"), "interest-consolidator.log");

        boolean ok = true;
        String output = "";
        try {
            System.out.println("Interest Consolidator v" + VERSION + "  args=" + Arrays.toString(args));

            // If the first argument is not an .xlsx name, treat every argument as an input
            // (PDF file or folder) and save "combined_interest.xlsx" next to the first input.
            String[] inputs;
            if (args[0].toLowerCase().endsWith(".xlsx") && args.length >= 2) {
                output = args[0];
                inputs = Arrays.copyOfRange(args, 1, args.length);
            } else {
                inputs = args;
                Path first = Paths.get(args[0]).toAbsolutePath();
                Path dir = Files.isDirectory(first) ? first : first.getParent();
                output = dir.resolve("combined_interest.xlsx").toString();
            }

            List<Path> pdfs = collectPdfs(inputs);
            if (pdfs.isEmpty()) {
                System.err.println("No PDF files found in: " + Arrays.toString(inputs));
                ok = false;
            } else {
                run(output, pdfs);
            }
        } catch (Throwable e) {
            ok = false;
            e.printStackTrace();
        } finally {
            System.out.flush();
            System.err.flush();
            System.setOut(oldOut);
            System.setErr(oldErr);
            try { Files.write(logFile, buf.toByteArray()); } catch (Exception ignored) { }
        }

        System.out.println("Log file: " + logFile);
        if (noConsole) {
            JTextArea area = new JTextArea(buf.toString("UTF-8") + "\nLog file: " + logFile, 16, 70);
            area.setEditable(false);
            JOptionPane.showMessageDialog(null, new JScrollPane(area),
                    ok ? "Done - saved to " + output : "Failed",
                    ok ? JOptionPane.INFORMATION_MESSAGE : JOptionPane.ERROR_MESSAGE);
        }
        if (!ok) System.exit(1);
    }

    /** Core logic shared by command-line and GUI modes. */
    static void run(String output, List<Path> pdfs) throws IOException {
        Map<String, Account> accounts = new LinkedHashMap<>();
        for (Path pdf : pdfs) {
            processPdf(pdf, accounts);
        }
        Map<String, HolderTotal> holderTotals = computeHolderTotals(accounts);
        writeWorkbook(output, accounts, holderTotals);
        System.out.printf("Processed %d PDF(s): %d unique accounts, %d holders -> %s%n",
                pdfs.size(), accounts.size(), holderTotals.size(), output);
    }

    // ---------- simple GUI (used by the Windows .exe) ----------

    private static void runGui() throws Exception {
        try {
            UIManager.setLookAndFeel(UIManager.getSystemLookAndFeelClassName());
        } catch (Exception ignored) { }

        JFileChooser in = new JFileChooser();
        in.setDialogTitle("Select the PDF files to combine");
        in.setMultiSelectionEnabled(true);
        in.setFileFilter(new FileNameExtensionFilter("PDF files (*.pdf)", "pdf"));
        if (in.showOpenDialog(null) != JFileChooser.APPROVE_OPTION || in.getSelectedFiles().length == 0) {
            return;
        }
        List<Path> pdfs = new ArrayList<>();
        for (File f : in.getSelectedFiles()) pdfs.add(f.toPath());

        JFileChooser out = new JFileChooser(in.getCurrentDirectory());
        out.setDialogTitle("Save combined spreadsheet as");
        out.setSelectedFile(new File(in.getCurrentDirectory(), "combined_interest.xlsx"));
        out.setFileFilter(new FileNameExtensionFilter("Excel workbook (*.xlsx)", "xlsx"));
        if (out.showSaveDialog(null) != JFileChooser.APPROVE_OPTION) return;
        File target = out.getSelectedFile();
        if (!target.getName().toLowerCase().endsWith(".xlsx")) {
            target = new File(target.getParentFile(), target.getName() + ".xlsx");
        }

        // capture console messages (warnings etc.) so they can be shown to the user
        java.io.ByteArrayOutputStream buf = new java.io.ByteArrayOutputStream();
        java.io.PrintStream capture = new java.io.PrintStream(buf, true, "UTF-8");
        java.io.PrintStream oldOut = System.out, oldErr = System.err;
        System.setOut(capture);
        System.setErr(capture);
        boolean ok = true;
        try {
            run(target.getAbsolutePath(), pdfs);
        } catch (Exception e) {
            ok = false;
            capture.println("ERROR: " + e);
        } finally {
            System.setOut(oldOut);
            System.setErr(oldErr);
        }

        JTextArea area = new JTextArea(buf.toString("UTF-8"), 16, 70);
        area.setEditable(false);
        JOptionPane.showMessageDialog(null, new JScrollPane(area),
                ok ? "Done - " + target.getName() : "Failed",
                ok ? JOptionPane.INFORMATION_MESSAGE : JOptionPane.ERROR_MESSAGE);
        if (ok && Desktop.isDesktopSupported()) {
            try { Desktop.getDesktop().open(target); } catch (Exception ignored) { }
        }
    }

    // ---------- input handling ----------

    private static List<Path> collectPdfs(String[] inputs) throws IOException {
        List<Path> result = new ArrayList<>();
        for (String in : inputs) {
            Path p = Paths.get(in);
            if (Files.isDirectory(p)) {
                try (Stream<Path> s = Files.list(p)) {
                    s.filter(f -> f.toString().toLowerCase().endsWith(".pdf"))
                     .sorted().forEach(result::add);
                }
            } else if (Files.isRegularFile(p)) {
                result.add(p);
            } else {
                System.err.println("WARNING: not found, skipping: " + in);
            }
        }
        return result;
    }

    // ---------- PDF parsing ----------

    private static void processPdf(Path pdf, Map<String, Account> accounts) throws IOException {
        String text;
        try (PDDocument doc = Loader.loadPDF(pdf.toFile())) {
            PDFTextStripper stripper = new PDFTextStripper();
            stripper.setSortByPosition(true);
            text = stripper.getText(doc);
        }

        String holder = extractHolder(text);
        if (holder == null) {
            System.err.println("WARNING: no 'Account holder name:' found in " + pdf.getFileName()
                    + " - using file name as holder.");
            holder = pdf.getFileName().toString();
        }

        int rows = 0;
        for (String line : text.split("\\R")) {
            Matcher m = ROW.matcher(line);
            if (!m.matches()) continue;

            String acct = m.group(1).trim();
            // an account number must contain digits and look like a number, not e.g. "Page 1 2"
            if (!acct.matches(".*\\d.*") || acct.replaceAll("\\D", "").length() < 4) continue;

            BigDecimal interest = toAmount(m.group(2));
            BigDecimal tds = toAmount(m.group(3));

            Account existing = accounts.get(acct);
            if (existing == null) {
                existing = new Account(acct, interest, tds);
                accounts.put(acct, existing);
            } else if (existing.interest.compareTo(interest) != 0 || existing.tds.compareTo(tds) != 0) {
                System.err.printf("WARNING: account %s has different amounts in %s than in %s "
                                + "(keeping first: %s / %s, found: %s / %s)%n",
                        acct, pdf.getFileName(), existing.sources, existing.interest, existing.tds, interest, tds);
            }
            existing.holders.add(holder);
            existing.sources.add(pdf.getFileName().toString());
            rows++;
        }
        System.out.printf("  %s: holder='%s', %d row(s)%n", pdf.getFileName(), holder, rows);
    }

    private static String extractHolder(String text) {
        Matcher m = HOLDER.matcher(text);
        if (!m.find()) return null;
        String name = m.group(1) == null ? "" : m.group(1).trim();
        if (name.isEmpty() && m.group(2) != null) {
            name = m.group(2).trim();   // name wrapped onto next line
        }
        name = name.replaceAll("\\s+", " ");
        return name.isEmpty() ? null : name;
    }

    private static BigDecimal toAmount(String s) {
        return new BigDecimal(s.replace(",", ""));
    }

    // ---------- totals ----------

    /** A joint account contributes to the total of every holder it belongs to. */
    private static Map<String, HolderTotal> computeHolderTotals(Map<String, Account> accounts) {
        Map<String, HolderTotal> totals = new TreeMap<>(String.CASE_INSENSITIVE_ORDER);
        for (Account a : accounts.values()) {
            for (String h : a.holders) {
                HolderTotal t = totals.computeIfAbsent(h, k -> new HolderTotal());
                t.accounts++;
                t.interest = t.interest.add(a.interest);
                t.tds = t.tds.add(a.tds);
            }
        }
        return totals;
    }

    // ---------- Excel output ----------

    private static void writeWorkbook(String path, Map<String, Account> accounts,
                                      Map<String, HolderTotal> totals) throws IOException {
        try (Workbook wb = new XSSFWorkbook()) {
            CellStyle header = wb.createCellStyle();
            Font bold = wb.createFont();
            bold.setBold(true);
            header.setFont(bold);
            header.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
            header.setFillPattern(FillPatternType.SOLID_FOREGROUND);

            CellStyle money = wb.createCellStyle();
            money.setDataFormat(wb.createDataFormat().getFormat("#,##0.00"));

            CellStyle moneyBold = wb.createCellStyle();
            moneyBold.cloneStyleFrom(money);
            moneyBold.setFont(bold);

            CellStyle boldStyle = wb.createCellStyle();
            boldStyle.setFont(bold);

            // Sheet 1: all unique accounts
            Sheet s1 = wb.createSheet("Combined Accounts");
            writeHeader(s1, header, "Account Number", "Account Holder(s)", "Interest Paid", "TDS Deducted", "Source File(s)");
            int r = 1;
            for (Account a : accounts.values()) {
                Row row = s1.createRow(r++);
                row.createCell(0).setCellValue(a.number);
                row.createCell(1).setCellValue(String.join(", ", a.holders));
                Cell ci = row.createCell(2);
                ci.setCellValue(a.interest.doubleValue());
                ci.setCellStyle(money);
                Cell ct = row.createCell(3);
                ct.setCellValue(a.tds.doubleValue());
                ct.setCellStyle(money);
                row.createCell(4).setCellValue(String.join(", ", a.sources));
            }
            Row grand = s1.createRow(r + 1);
            Cell gl = grand.createCell(1);
            gl.setCellValue("GRAND TOTAL (each account counted once)");
            gl.setCellStyle(boldStyle);
            if (!accounts.isEmpty()) {
                Cell gi = grand.createCell(2);
                gi.setCellFormula("SUM(C2:C" + r + ")");
                gi.setCellStyle(moneyBold);
                Cell gt = grand.createCell(3);
                gt.setCellFormula("SUM(D2:D" + r + ")");
                gt.setCellStyle(moneyBold);
            }
            autosize(s1, 5);
            s1.createFreezePane(0, 1);

            // Sheet 2: totals per account holder
            Sheet s2 = wb.createSheet("Totals by Holder");
            writeHeader(s2, header, "Account Holder", "No. of Accounts", "Total Interest Paid", "Total TDS Deducted");
            int r2 = 1;
            for (Map.Entry<String, HolderTotal> e : totals.entrySet()) {
                Row row = s2.createRow(r2++);
                row.createCell(0).setCellValue(e.getKey());
                row.createCell(1).setCellValue(e.getValue().accounts);
                Cell ci = row.createCell(2);
                ci.setCellValue(e.getValue().interest.doubleValue());
                ci.setCellStyle(money);
                Cell ct = row.createCell(3);
                ct.setCellValue(e.getValue().tds.doubleValue());
                ct.setCellStyle(money);
            }
            Row note = s2.createRow(r2 + 1);
            note.createCell(0).setCellValue(
                    "Note: joint accounts are counted in full under each holder, so holder totals can exceed the grand total.");
            autosize(s2, 4);
            s2.createFreezePane(0, 1);

            try (FileOutputStream out = new FileOutputStream(new File(path))) {
                wb.write(out);
            }
        }
    }

    private static void writeHeader(Sheet sheet, CellStyle style, String... titles) {
        Row row = sheet.createRow(0);
        for (int i = 0; i < titles.length; i++) {
            Cell c = row.createCell(i);
            c.setCellValue(titles[i]);
            c.setCellStyle(style);
        }
    }

    private static void autosize(Sheet sheet, int cols) {
        for (int i = 0; i < cols; i++) sheet.autoSizeColumn(i);
    }
}
