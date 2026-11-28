package com.example;

import org.apache.pdfbox.Loader;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.encryption.InvalidPasswordException;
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
            "Account\\s*holder'?s?\\s*name\\s*[:\\-\\u2013]?\\s*([^\\r\\n]*)(?:\\R\\s*([^\\r\\n]+))?",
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

    static final String VERSION = "1.6";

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

    // ---------- PDF passwords ----------

    /** Thrown when no available password opens a PDF. */
    static class PdfPasswordException extends IOException {
        PdfPasswordException(String message) { super(message); }
    }

    /** Candidate passwords, most recently successful first. */
    static final List<String> passwords = new ArrayList<>();
    /** Per-file passwords from "name.pdf=password" lines (key = lower-case file name). */
    static final Map<String, String> filePasswords = new HashMap<>();
    static boolean forceDialog = false;

    /**
     * Password file format - one entry per line:
     *   somepassword                 (tried on every protected PDF)
     *   statement1.pdf=somepassword  (used only for that file)
     *   # comment lines and blank lines are ignored
     */
    static void loadPasswordFile(Path f) throws IOException {
        List<String> lines;
        try {
            lines = Files.readAllLines(f, java.nio.charset.StandardCharsets.UTF_8);
        } catch (java.nio.charset.CharacterCodingException e) {
            lines = Files.readAllLines(f, java.nio.charset.StandardCharsets.ISO_8859_1);
        }
        int n = 0;
        for (int i = 0; i < lines.size(); i++) {
            String t = lines.get(i);
            if (i == 0 && t.startsWith("\uFEFF")) t = t.substring(1);
            if (t.trim().isEmpty() || t.trim().startsWith("#")) continue;
            int eq = t.indexOf('=');
            if (eq > 0 && t.substring(0, eq).trim().toLowerCase().endsWith(".pdf")) {
                filePasswords.put(t.substring(0, eq).trim().toLowerCase(), t.substring(eq + 1));
            } else {
                passwords.add(t);
            }
            n++;
        }
        System.out.println("Loaded " + n + " password entr" + (n == 1 ? "y" : "ies") + " from " + f);
    }

    private static void rememberPassword(String pw) {
        passwords.remove(pw);
        passwords.add(0, pw);
    }

    /** Opens a PDF, trying: no password, per-file password, known passwords, then asking the user. */
    static PDDocument openPdf(Path pdf) throws IOException {
        File f = pdf.toFile();
        try {
            return Loader.loadPDF(f);
        } catch (InvalidPasswordException e) {
            // password needed - fall through
        }

        List<String> tries = new ArrayList<>();
        String mapped = filePasswords.get(pdf.getFileName().toString().toLowerCase());
        if (mapped != null) tries.add(mapped);
        tries.addAll(passwords);
        for (String pw : tries) {
            try {
                PDDocument d = Loader.loadPDF(f, pw);
                rememberPassword(pw);
                return d;
            } catch (InvalidPasswordException e) {
                // try next
            }
        }

        for (int attempt = 0; attempt < 3; attempt++) {
            String pw = promptPassword(pdf.getFileName().toString(), attempt);
            if (pw == null) break;
            try {
                PDDocument d = Loader.loadPDF(f, pw);
                rememberPassword(pw);
                return d;
            } catch (InvalidPasswordException e) {
                System.err.println("Wrong password for " + pdf.getFileName());
            }
        }
        throw new PdfPasswordException("No valid password for " + pdf.getFileName());
    }

    private static String promptPassword(String fileName, int attempt) {
        String msg = "Password for " + fileName + (attempt > 0 ? "  (previous attempt was wrong)" : "") + ":";
        boolean dialog = forceDialog || (System.console() == null && !GraphicsEnvironment.isHeadless());
        if (dialog) {
            JPasswordField pf = new JPasswordField(20);
            int r = JOptionPane.showConfirmDialog(null, new Object[]{msg, pf},
                    "PDF password required (Cancel = skip this file)",
                    JOptionPane.OK_CANCEL_OPTION, JOptionPane.QUESTION_MESSAGE);
            return r == JOptionPane.OK_OPTION ? new String(pf.getPassword()) : null;
        }
        java.io.Console c = System.console();
        if (c != null) {
            char[] pw = c.readPassword("%s (leave blank to skip) ", msg);
            return (pw == null || pw.length == 0) ? null : new String(pw);
        }
        return null;
    }

    /** Hide password values when echoing the command line. */
    private static String maskArgs(String[] args) {
        String[] copy = args.clone();
        for (int i = 0; i < copy.length - 1; i++) {
            if (copy[i].equals("--password") || copy[i].equals("-p")) copy[i + 1] = "****";
        }
        return Arrays.toString(copy);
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
            System.out.println("Interest Consolidator v" + VERSION + "  args=" + maskArgs(args));

            // Options: --password <pw> (repeatable), --passwords-file <file>
            List<String> rest = new ArrayList<>();
            for (int i = 0; i < args.length; i++) {
                String a = args[i];
                if ((a.equals("--password") || a.equals("-p")) && i + 1 < args.length) {
                    passwords.add(args[++i]);
                } else if (a.equals("--dump-text")) {
                    dumpText = true;
                } else if (a.equals("--passwords-file") && i + 1 < args.length) {
                    loadPasswordFile(Paths.get(args[++i]));
                } else {
                    rest.add(a);
                }
            }
            if (rest.isEmpty()) {
                throw new IllegalArgumentException("No PDF file or folder given.\n"
                        + "Usage: [output.xlsx] <pdf-or-folder>... [--password PW]... [--passwords-file FILE]");
            }

            // If the first argument is not an .xlsx name, treat every argument as an input
            // (PDF file or folder) and save "combined_interest.xlsx" next to the first input.
            String[] inputs;
            if (rest.get(0).toLowerCase().endsWith(".xlsx") && rest.size() >= 2) {
                output = rest.get(0);
                inputs = rest.subList(1, rest.size()).toArray(new String[0]);
            } else {
                inputs = rest.toArray(new String[0]);
                Path first = Paths.get(inputs[0]).toAbsolutePath();
                Path dir = Files.isDirectory(first) ? first : first.getParent();
                output = dir.resolve("combined_interest.xlsx").toString();
            }

            // A "passwords.txt" inside an input folder is picked up automatically
            for (String in : inputs) {
                Path pf = Paths.get(in).resolve("passwords.txt");
                if (Files.isDirectory(Paths.get(in)) && Files.isRegularFile(pf)) loadPasswordFile(pf);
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
        List<String> skipped = new ArrayList<>();
        for (Path pdf : pdfs) {
            try {
                processPdf(pdf, accounts);
            } catch (PdfPasswordException | InvalidPasswordException e) {
                System.err.println("SKIPPED (password missing or incorrect): " + pdf.getFileName());
                skipped.add(pdf.getFileName() + "  -  password missing or incorrect");
            } catch (IOException e) {
                System.err.println("SKIPPED (" + e + "): " + pdf.getFileName());
                skipped.add(pdf.getFileName() + "  -  " + e);
            }
        }
        if (skipped.size() == pdfs.size()) {
            throw new IOException("None of the PDFs could be read, so no spreadsheet was written.");
        }
        Map<String, HolderTotal> holderTotals = computeHolderTotals(accounts);
        writeWorkbook(output, accounts, holderTotals, skipped);
        System.out.printf("Processed %d of %d PDF(s): %d unique accounts, %d holders -> %s%n",
                pdfs.size() - skipped.size(), pdfs.size(), accounts.size(), holderTotals.size(), output);
        if (!skipped.isEmpty()) {
            System.err.println("WARNING: " + skipped.size() + " file(s) were skipped, so the totals are INCOMPLETE:");
            for (String sk : skipped) System.err.println("   " + sk);
        }
    }

    // ---------- simple GUI (used by the Windows .exe) ----------

    private static void runGui() throws Exception {
        forceDialog = true;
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

    static boolean dumpText = false;

    private static final Pattern AMOUNT = Pattern.compile("-?[\\d,]*\\d(?:\\.\\d+)?");

    private static String extractText(PDDocument doc, boolean sort) throws IOException {
        PDFTextStripper stripper = new PDFTextStripper();
        stripper.setSortByPosition(sort);
        // Java's \\s does not match non-breaking spaces; the PDF puts one after the rupee sign.
        return stripper.getText(doc)
                .replaceAll("[\\u00A0\\u2007\\u202F\\u2000-\\u200B\\u2060\\uFEFF\\u20B9]", " ");
    }

    private static boolean isAccountNumber(String tok, int minDigits) {
        return tok.matches("[A-Za-z0-9/\\-]+") && tok.replaceAll("\\D", "").length() >= minDigits;
    }

    /** Returns {account, interest, tds} triples found in the text. */
    private static List<String[]> parseRows(String text) {
        List<String[]> rows = new ArrayList<>();

        // Strategy A: one table row per line
        for (String line : text.split("\\R")) {
            Matcher m = ROW.matcher(line);
            if (m.matches() && isAccountNumber(m.group(1).trim(), 4)) {
                rows.add(new String[]{m.group(1).trim(), m.group(2), m.group(3)});
            }
        }
        if (!rows.isEmpty()) return rows;

        // Strategy B: cells may be on separate lines - look for  <account> <amount> <amount>  in the token stream
        List<String> t = new ArrayList<>();
        for (String x : text.replace("\u20B9", " ").split("\\s+")) {
            if (x.isEmpty()) continue;
            String l = x.toLowerCase();
            if (l.equals("rs") || l.equals("rs.") || l.equals("inr")) continue;
            t.add(x);
        }
        for (int i = 0; i + 2 < t.size(); i++) {
            if (isAccountNumber(t.get(i), 6)
                    && AMOUNT.matcher(t.get(i + 1)).matches() && AMOUNT.matcher(t.get(i + 2)).matches()) {
                rows.add(new String[]{t.get(i), t.get(i + 1), t.get(i + 2)});
                i += 2;
            }
        }
        return rows;
    }

    private static final Pattern TOTAL_ROW = Pattern.compile(
            "(?im)^[ \\t]*Total[ \\t]+(-?[\\d,]*\\d(?:\\.\\d+)?)[ \\t]+(-?[\\d,]*\\d(?:\\.\\d+)?)[ \\t]*$");

    /** Compares the sum of the rows read with the PDF's own "Total" line(s). */
    private static void checkTotals(String name, String text, List<String[]> rows) {
        BigDecimal pdfInterest = BigDecimal.ZERO, pdfTds = BigDecimal.ZERO;
        int n = 0;
        Matcher m = TOTAL_ROW.matcher(text);
        while (m.find()) {
            pdfInterest = pdfInterest.add(toAmount(m.group(1)));
            pdfTds = pdfTds.add(toAmount(m.group(2)));
            n++;
        }
        if (n == 0 || rows.isEmpty()) return;
        BigDecimal rowInterest = BigDecimal.ZERO, rowTds = BigDecimal.ZERO;
        for (String[] r : rows) {
            rowInterest = rowInterest.add(toAmount(r[1]));
            rowTds = rowTds.add(toAmount(r[2]));
        }
        if (rowInterest.compareTo(pdfInterest) == 0 && rowTds.compareTo(pdfTds) == 0) {
            System.out.printf("  check OK: rows add up to the PDF's Total line(s) (interest %s, TDS %s)%n",
                    rowInterest, rowTds);
        } else {
            System.err.printf("WARNING: %s - rows add up to interest %s / TDS %s but the PDF's Total line(s) say %s / %s. "
                    + "Some rows may be missing or misread.%n", name, rowInterest, rowTds, pdfInterest, pdfTds);
        }
    }

    private static void processPdf(Path pdf, Map<String, Account> accounts) throws IOException {
        String name = pdf.getFileName().toString();
        String holder;
        List<String[]> rows;
        StringBuilder dump = new StringBuilder();
        int chars;
        String used;

        try (PDDocument doc = openPdf(pdf)) {
            String text = extractText(doc, true);
            dump.append("===== extracted with position sorting =====\n").append(text);
            rows = parseRows(text);
            used = text;
            holder = extractHolder(text);
            chars = text.replaceAll("\\s", "").length();

            if (rows.isEmpty() || holder == null) {   // retry using the PDF's own content order
                String raw = extractText(doc, false);
                dump.append("\n===== extracted in content order =====\n").append(raw);
                if (rows.isEmpty()) { rows = parseRows(raw); used = raw; }
                if (holder == null) holder = extractHolder(raw);
                chars = Math.max(chars, raw.replaceAll("\\s", "").length());
            }
        }

        boolean problem = rows.isEmpty() || holder == null;
        if (holder == null) {
            System.err.println("WARNING: no 'Account holder name' found in " + name + " - using file name as holder.");
            holder = name;
        }
        if (rows.isEmpty()) {
            System.err.println("WARNING: no 'account / interest / TDS' rows recognised in " + name);
        }
        if (chars < 50) {
            System.err.println("WARNING: almost no text could be extracted from " + name
                    + " - it may be a scanned image (needs OCR) or use unreadable fonts.");
        }
        checkTotals(name, used, rows);
        if (dumpText || problem) {
            Path dumpFile = Paths.get(System.getProperty("java.io.tmpdir"), name + ".extracted.txt");
            try {
                Files.write(dumpFile, dump.toString().getBytes(java.nio.charset.StandardCharsets.UTF_8));
                System.err.println("  extracted text saved to: " + dumpFile);
            } catch (IOException ignored) { }
        }

        for (String[] r : rows) {
            String acct = r[0].trim();
            BigDecimal interest = toAmount(r[1]);
            BigDecimal tds = toAmount(r[2]);

            Account existing = accounts.get(acct);
            if (existing == null) {
                existing = new Account(acct, interest, tds);
                accounts.put(acct, existing);
            } else if (existing.interest.compareTo(interest) != 0 || existing.tds.compareTo(tds) != 0) {
                System.err.printf("WARNING: account %s has different amounts in %s than in %s "
                                + "(keeping first: %s / %s, found: %s / %s)%n",
                        acct, name, existing.sources, existing.interest, existing.tds, interest, tds);
            }
            existing.holders.add(holder);
            existing.sources.add(name);
        }
        System.out.printf("  %s: holder='%s', %d row(s)%n", name, holder, rows.size());
    }

    /** Fallback: the label's first word ("Account") may be separated from "holder name:" by other cells. */
    private static final Pattern HOLDER_SHORT = Pattern.compile(
            "holder'?s?\\s*name\\s*[:\\-\\u2013]?\\s*([^\\r\\n]*)(?:\\R\\s*([^\\r\\n]+))?",
            Pattern.CASE_INSENSITIVE);

    /**
     * Split layout:   "Account <LAST NAME>"  on one line and
     *                 "holder name: <FIRST NAME>"  on the next  ->  "FIRST LAST".
     */
    private static final Pattern HOLDER_SPLIT = Pattern.compile(
            "(?im)^[ \\t]*Account[ \\t]+(?!holder|number)(\\S[^\\r\\n]*)\\R[ \\t]*holder[ \\t]*name[ \\t]*[:\\-\\u2013][ \\t]*(\\S[^\\r\\n]*)");

    private static String extractHolder(String text) {
        Matcher sp = HOLDER_SPLIT.matcher(text);
        if (sp.find()) {
            String full = (sp.group(2).trim() + " " + sp.group(1).trim()).replaceAll("\\s+", " ");
            if (!full.isEmpty()) return full;
        }
        Matcher m = HOLDER.matcher(text);
        if (!m.find()) {
            m = HOLDER_SHORT.matcher(text);
            if (!m.find()) return null;
        }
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
                                      Map<String, HolderTotal> totals, List<String> skipped) throws IOException {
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

            if (!skipped.isEmpty()) {
                Sheet s3 = wb.createSheet("Skipped Files");
                writeHeader(s3, header, "Skipped files - NOT included in the totals");
                int r3 = 1;
                for (String sk : skipped) s3.createRow(r3++).createCell(0).setCellValue(sk);
                autosize(s3, 1);
            }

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
