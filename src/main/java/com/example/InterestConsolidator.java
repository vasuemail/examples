package com.example;

import org.apache.pdfbox.Loader;
import org.apache.pdfbox.cos.COSName;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDDocumentInformation;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.PDResources;
import org.apache.pdfbox.pdmodel.interactive.form.PDAcroForm;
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
        final int format;      // 1 = Account/Interest/TDS layout, 2 = second bank's layout
        final String bank;     // label shown in the workbook
        final BigDecimal interest;
        final BigDecimal tds;
        final Set<String> holders = new LinkedHashSet<>();
        final Set<String> sources = new LinkedHashSet<>();

        Account(String number, int format, String bank, BigDecimal interest, BigDecimal tds) {
            this.number = number;
            this.format = format;
            this.bank = bank;
            this.interest = interest;
            this.tds = tds;
        }
    }

    static class HolderTotal {
        int accounts;
        BigDecimal interest = BigDecimal.ZERO;
        BigDecimal tds = BigDecimal.ZERO;
        int jointAccounts;
        BigDecimal jointInterest = BigDecimal.ZERO;
        BigDecimal jointTds = BigDecimal.ZERO;
    }

    static final String VERSION = "2.3";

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

    /** A PDF was opened but no account rows could be read from it. */
    static class NoDataException extends IOException {
        NoDataException(String message) { super(message); }
    }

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
    static final Set<Path> loadedFiles = new HashSet<>();

    private static Path resolveFile(String name, String[] inputs) {
        Path p = Paths.get(name);
        if (Files.isRegularFile(p)) return p;
        for (String in : inputs) {
            Path d = Paths.get(in);
            Path base = Files.isDirectory(d) ? d : d.toAbsolutePath().getParent();
            if (base != null && Files.isRegularFile(base.resolve(name))) return base.resolve(name);
        }
        return null;
    }

    static void loadPasswordFile(Path f) throws IOException {
        if (!loadedFiles.add(f.toAbsolutePath().normalize())) return;   // already loaded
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

            // Options (value may follow after a space or after "="):
            //   --password PW (repeatable)   --passwords-file FILE   --aliases FILE   --dump-text
            List<String> rest = new ArrayList<>();
            List<String> pwFiles = new ArrayList<>();
            List<String> aliasFiles = new ArrayList<>();
            for (int i = 0; i < args.length; i++) {
                String a = args[i];
                String val = null;
                if (a.startsWith("--") && a.indexOf('=') > 0) {
                    val = a.substring(a.indexOf('=') + 1);
                    a = a.substring(0, a.indexOf('='));
                }
                boolean valueOption = a.equals("--password") || a.equals("-p") || a.equals("--passwords-file")
                        || a.equals("--password-file") || a.equals("--aliases") || a.equals("--alias-file");
                if (valueOption) {
                    if (val == null) {
                        if (i + 1 >= args.length) throw new IllegalArgumentException("Option " + a + " needs a value");
                        val = args[++i];
                    }
                    if (a.equals("--password") || a.equals("-p")) passwords.add(val);
                    else if (a.startsWith("--password")) pwFiles.add(val);
                    else aliasFiles.add(val);
                } else if (a.equals("--dump-text")) {
                    dumpText = true;
                } else if (a.startsWith("--")) {
                    throw new IllegalArgumentException("Unknown option: " + a
                            + "  (known: --password, --passwords-file, --aliases, --dump-text)");
                } else {
                    rest.add(args[i]);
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

            // Files named with --passwords-file / --aliases: as given, else looked up inside the PDF folder
            for (String f : pwFiles) {
                Path found = resolveFile(f, inputs);
                if (found == null) System.err.println("WARNING: password file not found: " + f);
                else loadPasswordFile(found);
            }
            for (String f : aliasFiles) {
                Path found = resolveFile(f, inputs);
                if (found == null) System.err.println("WARNING: alias file not found: " + f);
                else loadAliasFile(found);
            }

            // A "passwords.txt" / "holder-aliases.txt" inside an input folder is picked up automatically
            for (String in : inputs) {
                Path pf = Paths.get(in).resolve("passwords.txt");
                if (Files.isDirectory(Paths.get(in)) && Files.isRegularFile(pf)) loadPasswordFile(pf);
                Path dirIn = Paths.get(in);
                if (Files.isDirectory(dirIn)) {
                    // any .txt file with "alias" in its name (holder-aliases.txt, holder-aliases.txt.txt, ...)
                    List<Path> aliasCandidates = new ArrayList<>();
                    try (Stream<Path> listing = Files.list(dirIn)) {
                        listing.filter(f -> Files.isRegularFile(f)
                                        && f.getFileName().toString().toLowerCase().contains("alias")
                                        && f.getFileName().toString().toLowerCase().endsWith(".txt"))
                                .sorted().forEach(aliasCandidates::add);
                    }
                    for (Path f : aliasCandidates) loadAliasFile(f);
                    if (aliasCandidates.isEmpty() && aliasFiles.isEmpty()) {
                        System.out.println("No alias file (holder-aliases.txt) found in "
                                + dirIn.toAbsolutePath() + " - optional, only needed if one person is spelled "
                                + "differently in different banks.");
                    }
                }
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
            } catch (NoDataException e) {
                System.err.println("SKIPPED (" + e.getMessage() + "): " + pdf.getFileName());
                skipped.add(pdf.getFileName() + "  -  " + e.getMessage());
            } catch (IOException e) {
                System.err.println("SKIPPED (" + e + "): " + pdf.getFileName());
                skipped.add(pdf.getFileName() + "  -  " + e);
            }
        }
        if (skipped.size() == pdfs.size()) {
            throw new IOException("None of the PDFs could be read, so no spreadsheet was written.");
        }
        Map<String, HolderTotal> holderTotals = computeHolderTotals(accounts.values());
        writeWorkbook(output, accounts.values(), skipped);
        System.out.printf("Processed %d of %d PDF(s): %d unique accounts, %d holders -> %s%n",
                pdfs.size() - skipped.size(), pdfs.size(), accounts.size(), holderTotals.size(), output);

        Map<String, Set<String>> holderBanks = new TreeMap<>(String.CASE_INSENSITIVE_ORDER);
        for (Account a : accounts.values()) {
            for (String h : a.holders) holderBanks.computeIfAbsent(h, k -> new TreeSet<>()).add(a.bank);
        }
        System.out.println("Account holders found (and the bank layouts they appear in):");
        for (Map.Entry<String, Set<String>> e : holderBanks.entrySet()) {
            System.out.println("   " + e.getKey() + "  ->  " + String.join(", ", e.getValue()));
        }
        if (bankLabels.size() > 1) {
            System.out.println("If one person is spelled differently in different banks' PDFs, add lines like\n"
                    + "   NAME AS IN BANK 2=NAME AS IN BANK 1\nto holder-aliases.txt in the PDF folder (or use --aliases FILE) and run again.");
        }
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

    // ----- second layout: ACCOUNT NUMBER, BR.CODE, A/C DESC, BALANCE AS ON, INTEREST PAID, INTEREST ACCRUAL,
    //       TOTAL TAX DEDUCTED, OVERHEAD TAX DEDUCTED, CURRENCY;  holder follows "A/CS in the name of" -----

    private static final String NUM = "-?[\\d,]*\\d(?:\\.\\d+)?";
    private static final Pattern DEC = Pattern.compile("-?[\\d,]*\\d\\.\\d+");

    private static final Pattern LABEL2 = Pattern.compile(
            "A\\s*/\\s*CS?\\s+in\\s+the\\s+name\\s+of", Pattern.CASE_INSENSITIVE);

    /** "A/CS in the name of" followed by the holder's four words (may wrap onto the next line). */
    private static final Pattern HOLDER2 = Pattern.compile(
            "A\\s*/\\s*CS?\\s+in\\s+the\\s+name\\s+of\\s*[:\\-\\u2013]?\\s*(\\S+(?:\\s+\\S+){3})", Pattern.CASE_INSENSITIVE);

    private static final Pattern ROW2 = Pattern.compile(
            "^\\s*(\\S+)\\s+(\\S+)\\s+(?:(.+?)\\s+)?(" + NUM + ")(?:\\s*(?:Cr|Dr)\\.?)?"
                    + "\\s+(" + NUM + ")\\s+(" + NUM + ")\\s+(" + NUM + ")\\s+(" + NUM + ")"
                    + "(?:\\s+([A-Za-z]{3}))?\\s*$", Pattern.CASE_INSENSITIVE);

    private static int detectFormat(String text) {
        if (LABEL2.matcher(text).find() || text.toUpperCase(java.util.Locale.ROOT).contains("BR.CODE")) return 2;
        return 1;
    }

    private static String extractHolder2(String text) {
        Matcher m = HOLDER2.matcher(text);
        if (!m.find()) return null;
        return m.group(1).trim().replaceAll("\\s+", " ");
    }

    /** Rows as {account, interest (paid + accrual), TDS (total tax + overhead tax)}. */
    private static List<String[]> parseRows2(String text) {
        List<String[]> rows = new ArrayList<>();

        // Strategy A: one table row per line
        for (String line : text.split("\\R")) {
            Matcher m = ROW2.matcher(line);
            if (m.matches() && isAccountNumber(m.group(1).trim(), 5)) {
                BigDecimal interest = toAmount(m.group(5)).add(toAmount(m.group(6)));
                BigDecimal tax = toAmount(m.group(7)).add(toAmount(m.group(8)));
                rows.add(new String[]{m.group(1).trim(), interest.toPlainString(), tax.toPlainString()});
            }
        }
        if (!rows.isEmpty()) return rows;

        // Strategy B: cells on separate lines - an account number followed (soon) by five decimal amounts:
        // balance, interest paid, interest accrual, total tax, overhead tax
        String[] tok = text.split("\\s+");
        for (int i = 0; i < tok.length; i++) {
            if (!isAccountNumber(tok[i], 6) || DEC.matcher(tok[i]).matches()) continue;
            for (int j = i + 1; j + 4 < tok.length && j <= i + 15; j++) {
                boolean five = true;
                for (int k = 0; k < 5 && five; k++) five = DEC.matcher(tok[j + k]).matches();
                if (five) {
                    BigDecimal interest = toAmount(tok[j + 1]).add(toAmount(tok[j + 2]));
                    BigDecimal tax = toAmount(tok[j + 3]).add(toAmount(tok[j + 4]));
                    rows.add(new String[]{tok[i], interest.toPlainString(), tax.toPlainString()});
                    i = j + 4;
                    break;
                }
            }
        }
        return rows;
    }

    private static final Pattern TOTAL_LINE2 = Pattern.compile(
            "(?im)^[ \\t]*(?:grand[ \\t]+)?total\\b([^\\r\\n]*)$");
    private static final Pattern NUM_ONLY = Pattern.compile(NUM);

    /**
     * "TOTAL" lines of the second layout: values under INTEREST PAID, INTEREST ACCRUAL, TOTAL TAX, OVERHEAD TAX
     * (a leading balance total is ignored if present). Returns {interest, tds} per TOTAL line found.
     */
    private static List<BigDecimal[]> parseTotals2(String text) {
        List<BigDecimal[]> out = new ArrayList<>();
        Matcher m = TOTAL_LINE2.matcher(text);
        while (m.find()) {
            List<BigDecimal> v = new ArrayList<>();
            for (String tok : m.group(1).trim().split("\\s+")) {
                if (NUM_ONLY.matcher(tok).matches()) v.add(toAmount(tok));
            }
            if (v.size() >= 4) {
                int n = v.size();
                out.add(new BigDecimal[]{v.get(n - 4).add(v.get(n - 3)), v.get(n - 2).add(v.get(n - 1))});
            }
        }
        if (!out.isEmpty()) return out;

        // cells on separate lines: the word TOTAL followed by a run of decimal amounts
        String[] tok = text.split("\\s+");
        for (int i = 0; i < tok.length; i++) {
            if (!tok[i].equalsIgnoreCase("total")) continue;
            List<BigDecimal> v = new ArrayList<>();
            for (int j = i + 1; j < tok.length && v.size() < 5 && DEC.matcher(tok[j]).matches(); j++) {
                v.add(toAmount(tok[j]));
            }
            if (v.size() >= 4) {
                int n = v.size();
                out.add(new BigDecimal[]{v.get(n - 4).add(v.get(n - 3)), v.get(n - 2).add(v.get(n - 1))});
            }
        }
        return out;
    }

    /** Compares the rows read with the PDF's own TOTAL line(s) (second layout). */
    private static void checkTotals2(String name, String text, List<String[]> rows) {
        List<BigDecimal[]> totals = parseTotals2(text);
        if (totals.isEmpty() || rows.isEmpty()) return;
        BigDecimal ri = BigDecimal.ZERO, rt = BigDecimal.ZERO;
        for (String[] r : rows) {
            ri = ri.add(toAmount(r[1]));
            rt = rt.add(toAmount(r[2]));
        }
        BigDecimal sumI = BigDecimal.ZERO, sumT = BigDecimal.ZERO;
        for (BigDecimal[] t : totals) {
            sumI = sumI.add(t[0]);
            sumT = sumT.add(t[1]);
        }
        BigDecimal[] last = totals.get(totals.size() - 1);   // a grand total printed after page/section totals
        boolean ok = (ri.compareTo(sumI) == 0 && rt.compareTo(sumT) == 0)
                || (ri.compareTo(last[0]) == 0 && rt.compareTo(last[1]) == 0);
        if (ok) {
            System.out.printf("  check OK: rows add up to the PDF's TOTAL line (interest %s, TDS %s)%n", ri, rt);
        } else {
            System.err.printf("WARNING: %s - rows add up to interest %s / TDS %s but the PDF's TOTAL line says %s / %s. "
                    + "Some rows may be missing or misread.%n", name, ri, rt, last[0], last[1]);
        }
    }

    // ----- bank labels and holder aliases -----

    static final Map<Integer, String> bankLabels = new HashMap<>();
    /** Maps a holder name as printed in a PDF to the name to use for summing (see holder-aliases.txt). */
    static final Map<String, String> aliases = new HashMap<>();

    private static String normName(String n) {
        return n.trim().replaceAll("\\s+", " ").toUpperCase(java.util.Locale.ROOT);
    }

    /** Label = text before the first "_" of the first file seen in that layout (e.g. BOI_xxx.pdf -> BOI). */
    private static String bankLabel(int format, String fileName) {
        String l = bankLabels.get(format);
        if (l != null) return l;
        int us = fileName.indexOf('_');
        l = (us > 0 ? fileName.substring(0, us) : "Bank " + format).toUpperCase(java.util.Locale.ROOT)
                .replaceAll("[^A-Z0-9 ]", "").trim();
        if (l.isEmpty()) l = "BANK " + format;
        if (bankLabels.containsValue(l)) l = l + "-" + format;
        bankLabels.put(format, l);
        return l;
    }

    /** Alias file: one "NAME AS IN PDF=NAME TO USE" per line; # starts a comment. */
    static void loadAliasFile(Path f) throws IOException {
        if (!loadedFiles.add(f.toAbsolutePath().normalize())) return;   // already loaded
        List<String> lines;
        try {
            lines = Files.readAllLines(f, java.nio.charset.StandardCharsets.UTF_8);
        } catch (java.nio.charset.CharacterCodingException e) {
            lines = Files.readAllLines(f, java.nio.charset.StandardCharsets.ISO_8859_1);
        }
        int n = 0;
        for (String line : lines) {
            String t = line.replace("\uFEFF", "").trim();
            int eq = t.indexOf('=');
            if (t.isEmpty() || t.startsWith("#") || eq <= 0) continue;
            aliases.put(normName(t.substring(0, eq)), normName(t.substring(eq + 1)));
            n++;
        }
        System.out.println("Loaded " + n + " holder alias(es) from " + f);
    }

    // ----- per-PDF processing -----

    static class Parsed {
        int format = 1;
        List<String[]> rows = new ArrayList<>();
        String holder;
    }

    private static Parsed parseText(String text) {
        Parsed p = new Parsed();
        p.format = detectFormat(text);
        if (p.format == 2) {
            p.rows = parseRows2(text);
            p.holder = extractHolder2(text);
        } else {
            p.rows = parseRows(text);
            p.holder = extractHolder(text);
        }
        return p;
    }

    /** Diagnostics for a PDF that yields (almost) no text: what does the file actually contain? */
    private static void describePdf(PDDocument doc, String textSample) {
        try {
            StringBuilder sb = new StringBuilder("  PDF info: pages=" + doc.getNumberOfPages()
                    + ", encrypted=" + doc.isEncrypted());
            PDDocumentInformation info = doc.getDocumentInformation();
            if (info != null) {
                sb.append(", producer='").append(info.getProducer()).append("', creator='")
                  .append(info.getCreator()).append("'");
            }
            if (doc.getNumberOfPages() > 0) {
                PDPage page = doc.getPage(0);
                PDResources res = page.getResources();
                int fonts = 0, images = 0, xforms = 0;
                if (res != null) {
                    for (COSName n : res.getFontNames()) fonts++;
                    for (COSName n : res.getXObjectNames()) {
                        if (res.isImageXObject(n)) images++; else xforms++;
                    }
                }
                sb.append(", page1: fonts=").append(fonts).append(", images=").append(images)
                  .append(", other-objects=").append(xforms)
                  .append(", annotations=").append(page.getAnnotations().size());
            }
            PDAcroForm form = doc.getDocumentCatalog().getAcroForm();
            sb.append(", formFields=").append(form == null ? 0 : form.getFields().size());
            System.err.println(sb);
            String sample = textSample.replaceAll("\\s+", " ").trim();
            if (sample.length() > 120) sample = sample.substring(0, 120);
            System.err.println("  text sample: [" + sample + "]");
        } catch (Throwable e) {
            System.err.println("  (could not read PDF details: " + e + ")");
        }
    }

    private static void processPdf(Path pdf, Map<String, Account> accounts) throws IOException {
        String name = pdf.getFileName().toString();
        StringBuilder dump = new StringBuilder();
        int chars;
        String used;
        Parsed best;

        try (PDDocument doc = openPdf(pdf)) {
            String text = extractText(doc, true);
            dump.append("===== extracted with position sorting =====\n").append(text);
            best = parseText(text);
            used = text;
            chars = text.replaceAll("\\s", "").length();

            if (best.rows.isEmpty() || best.holder == null) {   // retry using the PDF's own content order
                String raw = extractText(doc, false);
                dump.append("\n===== extracted in content order =====\n").append(raw);
                Parsed alt = parseText(raw);
                if (best.rows.isEmpty() && !alt.rows.isEmpty()) {
                    best.rows = alt.rows;
                    best.format = alt.format;
                    used = raw;
                }
                if (best.holder == null) best.holder = alt.holder;
                chars = Math.max(chars, raw.replaceAll("\\s", "").length());
            }
            if (chars < 50) describePdf(doc, text);
        }

        int format = best.format;
        List<String[]> rows = best.rows;
        String holder = best.holder;
        boolean noText = chars < 50;

        if (noText) {
            System.err.println("WARNING: " + name + " has almost no readable text (" + chars + " characters). "
                    + "It is probably a scanned image or a picture of a page, so the layout cannot be detected "
                    + "and its figures cannot be read (OCR would be needed).");
        } else {
            if (holder == null && !rows.isEmpty()) {
                System.err.println("WARNING: no " + (format == 2 ? "'A/CS in the name of'" : "'Account holder name'")
                        + " found in " + name + " - using file name as holder.");
            }
            if (rows.isEmpty()) {
                System.err.println("WARNING: no table rows recognised in " + name + " (layout "
                        + (format == 2 ? "2: account / interest paid / accrual / tax" : "1: account / interest / TDS") + ")");
            }
        }

        if (dumpText || rows.isEmpty() || holder == null) {
            Path dumpFile = Paths.get(System.getProperty("java.io.tmpdir"), name + ".extracted.txt");
            try {
                Files.write(dumpFile, dump.toString().getBytes(java.nio.charset.StandardCharsets.UTF_8));
                System.err.println("  extracted text saved to: " + dumpFile);
            } catch (IOException ignored) { }
        }

        if (rows.isEmpty()) {
            // not counted as processed: it is listed as skipped so the totals are flagged as incomplete
            throw new NoDataException(noText ? "no readable text - probably a scanned image (OCR needed)"
                    : "no account rows recognised in this layout");
        }

        String bank = bankLabel(format, name);
        if (holder == null) holder = name;
        holder = normName(holder);
        String aliased = aliases.get(holder);
        if (aliased != null) holder = aliased;

        if (format == 1) checkTotals(name, used, rows);
        else checkTotals2(name, used, rows);
        for (String[] r : rows) {
            String acct = r[0].trim();
            BigDecimal interest = toAmount(r[1]);
            BigDecimal tds = toAmount(r[2]);

            String key = format + "|" + acct;
            Account existing = accounts.get(key);
            if (existing == null) {
                existing = new Account(acct, format, bank, interest, tds);
                accounts.put(key, existing);
            } else if (existing.interest.compareTo(interest) != 0 || existing.tds.compareTo(tds) != 0) {
                System.err.printf("WARNING: account %s has different amounts in %s than in %s "
                                + "(keeping first: %s / %s, found: %s / %s)%n",
                        acct, name, existing.sources, existing.interest, existing.tds, interest, tds);
            }
            existing.holders.add(holder);
            existing.sources.add(name);
        }
        System.out.printf("  %s [%s]: holder='%s', %d row(s)%n", name, bank, holder, rows.size());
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
    private static Map<String, HolderTotal> computeHolderTotals(Collection<Account> accounts) {
        Map<String, HolderTotal> totals = new TreeMap<>(String.CASE_INSENSITIVE_ORDER);
        for (Account a : accounts) {
            for (String h : a.holders) {
                HolderTotal t = totals.computeIfAbsent(h, k -> new HolderTotal());
                t.accounts++;
                t.interest = t.interest.add(a.interest);
                t.tds = t.tds.add(a.tds);
                if (a.holders.size() > 1) {
                    t.jointAccounts++;
                    t.jointInterest = t.jointInterest.add(a.interest);
                    t.jointTds = t.jointTds.add(a.tds);
                }
            }
        }
        return totals;
    }

    // ---------- Excel output ----------

    private static void setMoney(Row row, int col, BigDecimal v, CellStyle style) {
        Cell c = row.createCell(col);
        c.setCellValue(v.doubleValue());
        c.setCellStyle(style);
    }

    private static void setText(Row row, int col, String v, CellStyle style) {
        Cell c = row.createCell(col);
        c.setCellValue(v);
        if (style != null) c.setCellStyle(style);
    }

    private static void setCount(Row row, int col, int v, CellStyle style) {
        Cell c = row.createCell(col);
        c.setCellValue(v);
        if (style != null) c.setCellStyle(style);
    }

    static class Styles {
        CellStyle header, band, money, moneyBold, bold;
    }

    private static String sheetName(Workbook wb, String prefix, String suffix) {
        String base = (prefix + " - " + suffix).replaceAll("[\\[\\]:*?/\\\\]", "");
        if (base.length() > 31) base = base.substring(0, 31);
        String name = base;
        int n = 2;
        while (wb.getSheet(name) != null) {
            String tail = "~" + n++;
            name = base.substring(0, Math.min(base.length(), 31 - tail.length())) + tail;
        }
        return name;
    }

    private static void writeWorkbook(String path, Collection<Account> allAccounts, List<String> skipped)
            throws IOException {
        try (Workbook wb = new XSSFWorkbook()) {
            Styles st = new Styles();
            st.header = wb.createCellStyle();
            Font bold = wb.createFont();
            bold.setBold(true);
            st.header.setFont(bold);
            st.header.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
            st.header.setFillPattern(FillPatternType.SOLID_FOREGROUND);

            st.band = wb.createCellStyle();
            st.band.setFont(bold);
            st.band.setFillForegroundColor(IndexedColors.LIGHT_CORNFLOWER_BLUE.getIndex());
            st.band.setFillPattern(FillPatternType.SOLID_FOREGROUND);

            st.money = wb.createCellStyle();
            st.money.setDataFormat(wb.createDataFormat().getFormat("#,##0.00"));
            st.moneyBold = wb.createCellStyle();
            st.moneyBold.cloneStyleFrom(st.money);
            st.moneyBold.setFont(bold);
            st.bold = wb.createCellStyle();
            st.bold.setFont(bold);

            List<String> banks = new ArrayList<>();
            for (Account a : allAccounts) if (!banks.contains(a.bank)) banks.add(a.bank);

            // all banks together: holders with the same name are summed across banks
            writeScope(wb, st, "All Banks", allAccounts, banks.size() > 1 ? banks : null);
            // and each bank on its own (only worth separate sheets if there is more than one)
            if (banks.size() > 1) {
                for (String bank : banks) {
                    List<Account> mine = new ArrayList<>();
                    for (Account a : allAccounts) if (a.bank.equals(bank)) mine.add(a);
                    writeScope(wb, st, bank, mine, null);
                }
            }

            if (!skipped.isEmpty()) {
                Sheet sk = wb.createSheet(sheetName(wb, "Skipped", "Files"));
                writeHeader(sk, st.header, "Skipped files - NOT included in the totals");
                int rr = 1;
                for (String x : skipped) sk.createRow(rr++).createCell(0).setCellValue(x);
                autosize(sk, 1);
            }

            wb.getCreationHelper().createFormulaEvaluator().evaluateAll();   // store formula results in the file

            try (FileOutputStream out = new FileOutputStream(new File(path))) {
                wb.write(out);
            }
        }
    }

    /** Writes the three report sheets (totals by holder, accounts by holder, all accounts) for a set of accounts. */
    private static void writeScope(Workbook wb, Styles st, String prefix, Collection<Account> accts,
                                   List<String> bankColumns) {
        if (accts.isEmpty()) return;
        Map<String, HolderTotal> totals = computeHolderTotals(accts);

        BigDecimal allInterest = BigDecimal.ZERO, allTds = BigDecimal.ZERO;
        for (Account a : accts) {
            allInterest = allInterest.add(a.interest);
            allTds = allTds.add(a.tds);
        }

        // per-bank figures for the "all banks" summary
        Map<String, Map<String, HolderTotal>> perBank = new LinkedHashMap<>();
        Map<String, BigDecimal[]> bankSums = new LinkedHashMap<>();   // {accounts, interest, tds}
        if (bankColumns != null) {
            for (String bank : bankColumns) {
                List<Account> mine = new ArrayList<>();
                BigDecimal bi = BigDecimal.ZERO, bt = BigDecimal.ZERO;
                for (Account a : accts) {
                    if (a.bank.equals(bank)) {
                        mine.add(a);
                        bi = bi.add(a.interest);
                        bt = bt.add(a.tds);
                    }
                }
                perBank.put(bank, computeHolderTotals(mine));
                bankSums.put(bank, new BigDecimal[]{BigDecimal.valueOf(mine.size()), bi, bt});
            }
        }

        // ---- Totals by Holder ----
        Sheet s1 = wb.createSheet(sheetName(wb, prefix, "Totals"));
        List<String> heads = new ArrayList<>(Arrays.asList("Account Holder", "Unique Accounts", "Total Interest Paid",
                "Total TDS Deducted", "Of which joint accounts", "Joint Interest", "Joint TDS"));
        if (bankColumns != null) {
            for (String bank : bankColumns) {
                heads.add(bank + " Accounts");
                heads.add(bank + " Interest");
                heads.add(bank + " TDS");
            }
        }
        writeHeader(s1, st.header, heads.toArray(new String[0]));
        int r = 1;
        for (Map.Entry<String, HolderTotal> e : totals.entrySet()) {
            HolderTotal t = e.getValue();
            Row row = s1.createRow(r++);
            setText(row, 0, e.getKey(), null);
            setCount(row, 1, t.accounts, null);
            setMoney(row, 2, t.interest, st.money);
            setMoney(row, 3, t.tds, st.money);
            setCount(row, 4, t.jointAccounts, null);
            setMoney(row, 5, t.jointInterest, st.money);
            setMoney(row, 6, t.jointTds, st.money);
            int col = 7;
            if (bankColumns != null) {
                for (String bank : bankColumns) {
                    HolderTotal bt = perBank.get(bank).get(e.getKey());
                    setCount(row, col++, bt == null ? 0 : bt.accounts, null);
                    setMoney(row, col++, bt == null ? BigDecimal.ZERO : bt.interest, st.money);
                    setMoney(row, col++, bt == null ? BigDecimal.ZERO : bt.tds, st.money);
                }
            }
        }
        r++;
        Row all = s1.createRow(r++);
        setText(all, 0, "ALL HOLDERS COMBINED (each account counted once)", st.bold);
        setCount(all, 1, accts.size(), st.bold);
        setMoney(all, 2, allInterest, st.moneyBold);
        setMoney(all, 3, allTds, st.moneyBold);
        if (bankColumns != null) {
            int col = 7;
            for (String bank : bankColumns) {
                BigDecimal[] bs = bankSums.get(bank);
                setCount(all, col++, bs[0].intValue(), st.bold);
                setMoney(all, col++, bs[1], st.moneyBold);
                setMoney(all, col++, bs[2], st.moneyBold);
            }
        }
        r++;
        setText(s1.createRow(r), 0,
                "Within each holder every account is counted once. A joint account is included in the totals of each of "
                        + "its holders, so the holder rows add up to more than the combined row.", null);
        autosize(s1, heads.size());
        s1.createFreezePane(1, 1);

        // ---- By Holder: accounts under each holder, with a total per holder ----
        Sheet s2 = wb.createSheet(sheetName(wb, prefix, "By Holder"));
        writeHeader(s2, st.header, "Account Number", "Bank", "Interest Paid", "TDS Deducted", "Also held by", "Source File(s)");
        Map<String, List<Account>> byHolder = new TreeMap<>(String.CASE_INSENSITIVE_ORDER);
        for (Account a : accts) {
            for (String h : a.holders) byHolder.computeIfAbsent(h, k -> new ArrayList<>()).add(a);
        }
        int r2 = 1;
        for (Map.Entry<String, List<Account>> e : byHolder.entrySet()) {
            String holderName = e.getKey();
            Row hr = s2.createRow(r2++);
            setText(hr, 0, holderName, st.band);
            for (int c = 1; c < 6; c++) hr.createCell(c).setCellStyle(st.band);

            int first = r2 + 1;                      // Excel row number of the first account row
            for (Account a : e.getValue()) {
                Row row = s2.createRow(r2++);
                setText(row, 0, a.number, null);
                setText(row, 1, a.bank, null);
                setMoney(row, 2, a.interest, st.money);
                setMoney(row, 3, a.tds, st.money);
                Set<String> others = new LinkedHashSet<>(a.holders);
                others.remove(holderName);
                setText(row, 4, String.join(", ", others), null);
                setText(row, 5, String.join(", ", a.sources), null);
            }
            int last = r2;                           // Excel row number of the last account row

            Row tr = s2.createRow(r2++);
            setText(tr, 0, "TOTAL for " + holderName + " (" + e.getValue().size() + " accounts)", st.bold);
            Cell ti = tr.createCell(2);
            ti.setCellFormula("SUM(C" + first + ":C" + last + ")");
            ti.setCellStyle(st.moneyBold);
            Cell tt = tr.createCell(3);
            tt.setCellFormula("SUM(D" + first + ":D" + last + ")");
            tt.setCellStyle(st.moneyBold);
            r2++;                                    // blank line between holders
        }
        autosize(s2, 6);
        s2.createFreezePane(0, 1);

        // ---- Accounts: every unique account once ----
        Sheet s3 = wb.createSheet(sheetName(wb, prefix, "Accounts"));
        writeHeader(s3, st.header, "Account Number", "Bank", "Account Holder(s)", "Interest Paid", "TDS Deducted", "Source File(s)");
        int r3 = 1;
        for (Account a : accts) {
            Row row = s3.createRow(r3++);
            setText(row, 0, a.number, null);
            setText(row, 1, a.bank, null);
            setText(row, 2, String.join(", ", a.holders), null);
            setMoney(row, 3, a.interest, st.money);
            setMoney(row, 4, a.tds, st.money);
            setText(row, 5, String.join(", ", a.sources), null);
        }
        Row grand = s3.createRow(r3 + 1);
        setText(grand, 2, "ALL HOLDERS COMBINED (" + accts.size() + " unique accounts)", st.bold);
        Cell gi = grand.createCell(3);
        gi.setCellFormula("SUM(D2:D" + r3 + ")");
        gi.setCellStyle(st.moneyBold);
        Cell gt = grand.createCell(4);
        gt.setCellFormula("SUM(E2:E" + r3 + ")");
        gt.setCellStyle(st.moneyBold);
        autosize(s3, 6);
        s3.createFreezePane(0, 1);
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
