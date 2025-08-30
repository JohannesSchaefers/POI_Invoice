/*
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import org.apache.pdfbox.Loader;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class POI_Invoice {

    public static void main(String[] args) {
        String directoryPath = System.getProperty("user.dir"); // Use current working directory
        double totalSum = 0.0;
        String excelFilePath = "invoice_amounts.xlsx"; // Output in current working directory

        // List of substrings to exclude in filenames (case-insensitive)
        String[] excludeSubstrings = {"Kny", "8Mylez", "Cargoboard"};
        // List of substrings to make amounts negative (case-insensitive)
        String[] negativeSubstrings = {"credit", "Storn"};

        // Create Excel workbook and sheet
        Workbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("Invoice Amounts");
        int rowNum = 0;

        // Create a data format for custom number formatting
        DataFormat dataFormat = workbook.createDataFormat();
        CellStyle numberStyle = workbook.createCellStyle();
//        numberStyle.setDataFormat(dataFormat.getFormat("#,##0;-#,##0")); // German-style: 100 → 100; 100,5 → 100,5; 100,50 → 100,50
        numberStyle.setDataFormat(dataFormat.getFormat("#,##0.00;-#,##0.00"));
        // Create header row
        Row headerRow = sheet.createRow(rowNum++);
        headerRow.createCell(0).setCellValue("PDF File Name");
        headerRow.createCell(1).setCellValue("Amount");

        try {
            Path dir = Paths.get(directoryPath);
            for (Path path : (Iterable<Path>) Files.list(dir)::iterator) {
                String fileName = path.getFileName().toString();
                if (!fileName.toLowerCase().endsWith(".pdf")) {
                    continue;
                }

                // Check if filename contains any excluded substrings (case-insensitive)
                boolean exclude = false;
                String fileNameLower = fileName.toLowerCase();
                for (String substring : excludeSubstrings) {
                    if (fileNameLower.contains(substring.toLowerCase())) {
                        exclude = true;
                        break;
                    }
                }
                if (exclude) {
                    System.out.println("Skipping file: " + path.getFileName() + " (contains excluded substring)");
                    continue;
                }

                // Check if filename contains negative substrings (case-insensitive)
                boolean isNegative = false;
                for (String substring : negativeSubstrings) {
                    if (fileNameLower.contains(substring.toLowerCase())) {
                        isNegative = true;
                        break;
                    }
                }

                try {
                    PDDocument document = Loader.loadPDF(path.toFile());
                    PDFTextStripper pdfStripper = new PDFTextStripper();
                    String pdfText = pdfStripper.getText(document);
                    document.close();

                    // Create a new row for each PDF
                    Row row = sheet.createRow(rowNum++);
                    row.createCell(0).setCellValue(path.getFileName().toString());

                    String amountStr = extractAmount(pdfText);
                    if (amountStr != null) {
                        double amount = Double.parseDouble(amountStr);
                        // Apply negative sign if filename contains 'credit' or 'Storn'
                        if (isNegative) {
                            amount = -amount;
                        }
                        // Write amount to Excel as double (always numeric)
                        Cell amountCell = row.createCell(1);
                        amountCell.setCellValue(amount);
                        amountCell.setCellStyle(numberStyle); // Applies #,##0
                        System.out.println(path.getFileName() + " -> Betrag: " + (isNegative ? "-" : "") + amountStr + " EUR");
                        totalSum += amount;
                    } else {
                        // Write "Not Found" to Excel
                        row.createCell(1).setCellValue("Not Found");
                    }

                    Thread.sleep(1000);
                } catch (IOException | InterruptedException e) {
                    System.err.println("Fehler bei Datei " + path.getFileName() + ": " + e.getMessage());
                    // Write error to Excel
                    Row row = sheet.createRow(rowNum++);
                    row.createCell(0).setCellValue(path.getFileName().toString());
                    row.createCell(1).setCellValue("Error: " + e.getMessage());
                }
            }

            // Write total sum to Excel
            Row totalRow = sheet.createRow(rowNum++);
            totalRow.createCell(0).setCellValue("Total Sum");
            Cell totalCell = totalRow.createCell(1);
            totalCell.setCellValue(totalSum);
            totalCell.setCellStyle(numberStyle); // Applies #,##0

            // Auto-size columns
            sheet.autoSizeColumn(0);
            sheet.autoSizeColumn(1);

            // Write the workbook to a file
            try (FileOutputStream fileOut = new FileOutputStream(excelFilePath)) {
                workbook.write(fileOut);
            }

            System.out.println("\nGesamtsumme: " + String.format("%.2f", totalSum) + " EUR");
            System.out.println("Results written to " + excelFilePath);

        } catch (IOException e) {
            System.err.println("Fehler beim Lesen des Verzeichnisses: " + e.getMessage());
        } finally {
            // Close the workbook
            try {
                workbook.close();
            } catch (IOException e) {
                System.err.println("Fehler beim Schließen des Workbooks: " + e.getMessage());
            }
        }
    }

    private static String extractAmount(String text) {
        // Number: thousand separators + optional decimal part
        String numberOnly = "\\d{1,3}(?:[.,]\\d{3})*(?:[.,]\\d{1,2})?";

        // Case 1: Grand Total — keyword then number, optional € or EUR
        Pattern grandTotalPattern = Pattern.compile(
                "(?i)Grand\\s*Total[\\s\\r\\n]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?"
        );

        // Case 2: Amount — number, optional €, then "Gesamt Netto"
        Pattern gesamtNettoPattern = Pattern.compile(
                "(" + numberOnly + ")\\s*(?:€|EUR)?\\s*(?i)Gesamt\\s*Netto"
        );

        // Case 3: Invoice Amount — e.g., "19% V.A.T. applied to invoice amount 2,080.00 €"
        Pattern invoiceAmountPattern = Pattern.compile(
                "(?i)invoice\\s*amount[\\s\\r\\n]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?"
        );

        // Case 4: Total ex V.A.T. — e.g., "Total ex V.A.T. 2,080.00 €"
        Pattern totalExVatPattern = Pattern.compile(
                "(?i)Total\\s*ex\\s*V\\.?A\\.?T\\.?[\\s\\r\\n]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?"
        );

        Matcher m1 = grandTotalPattern.matcher(text);
        if (m1.find()) {
            System.out.println("Matched Grand Total: " + m1.group(1));
            return normalizeNumber(m1.group(1));
        }

        Matcher m2 = gesamtNettoPattern.matcher(text);
        if (m2.find()) {
            System.out.println("Matched Gesamt Netto: " + m2.group(1));
            return normalizeNumber(m2.group(1)); // Fixed: use m2 instead of m1
        }

        Matcher m3 = invoiceAmountPattern.matcher(text);
        if (m3.find()) {
            System.out.println("Matched Invoice Amount: " + m3.group(1));
            return normalizeNumber(m3.group(1));
        }

        Matcher m4 = totalExVatPattern.matcher(text);
        if (m4.find()) {
            System.out.println("Matched Total ex V.A.T.: " + m4.group(1));
            return normalizeNumber(m4.group(1));
        }

        return null;
    }

    private static String normalizeNumber(String raw) {
        System.out.println("Raw number: " + raw);
        // Remove thousand separators
        raw = raw.replaceAll("(?<=\\d)[.,](?=\\d{3}(\\D|$))", "");
        // Replace decimal comma with dot
        raw = raw.replace(',', '.');
        // Remove € or any non-numeric characters except decimal point
        raw = raw.replaceAll("[^0-9.]", "");
        System.out.println("Normalized number: " + raw);
        return raw;
    }
}
*/

/*

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import org.apache.pdfbox.Loader;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class POI_Invoice {

    public static void main(String[] args) {
        String directoryPath = System.getProperty("user.dir"); // Use current working directory
        double totalSum = 0.0;
        String excelFilePath = "invoice_amounts.xlsx"; // Output in current working directory

        // List of substrings to exclude in filenames (case-insensitive)
        String[] excludeSubstrings = {"Kny", "8Mylez", "Cargoboard"};
        // List of substrings to make amounts negative (case-insensitive)
        String[] negativeSubstrings = {"Credit", "Storn"};

        // Create Excel workbook and sheet
        Workbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("Invoice Amounts");
        int rowNum = 0;

        // Create a data format for custom number formatting
        DataFormat dataFormat = workbook.createDataFormat();
        CellStyle numberStyle = workbook.createCellStyle();
        numberStyle.setDataFormat(dataFormat.getFormat("#,##0.00;-#,##0.00"));
        // Create header row
        Row headerRow = sheet.createRow(rowNum++);
        headerRow.createCell(0).setCellValue("PDF File Name");
        headerRow.createCell(1).setCellValue("Amount");

        try {
            Path dir = Paths.get(directoryPath);
            for (Path path : (Iterable<Path>) Files.list(dir)::iterator) {
                String fileName = path.getFileName().toString();
                if (!fileName.toLowerCase().endsWith(".pdf")) {
                    continue;
                }

                // Check if filename contains any excluded substrings (case-insensitive)
                boolean exclude = false;
                String fileNameLower = fileName.toLowerCase();
                for (String substring : excludeSubstrings) {
                    if (fileNameLower.contains(substring.toLowerCase())) {
                        exclude = true;
                        break;
                    }
                }
                if (exclude) {
                    System.out.println("Skipping file: " + path.getFileName() + " (contains excluded substring)");
                    continue;
                }

                // Check if filename contains negative substrings (case-insensitive)
                boolean isNegative = false;
                for (String substring : negativeSubstrings) {
                    if (fileNameLower.contains(substring.toLowerCase())) {
                        isNegative = true;
                        break;
                    }
                }

                try {
                    PDDocument document = Loader.loadPDF(path.toFile());
                    PDFTextStripper pdfStripper = new PDFTextStripper();
                    String pdfText = pdfStripper.getText(document);
                    document.close();

                    // Create a new row for each PDF
                    Row row = sheet.createRow(rowNum++);
                    row.createCell(0).setCellValue(path.getFileName().toString());

                    String amountStr = extractAmount(pdfText);
                    if (amountStr != null) {
                        double amount = Double.parseDouble(amountStr);
                        // Apply negative sign if filename contains 'credit' or 'Storn'
                        if (isNegative) {
                            amount = -amount;
                        }
                        // Write amount to Excel as double (always numeric)
                        Cell amountCell = row.createCell(1);
                        amountCell.setCellValue(amount);
                        amountCell.setCellStyle(numberStyle); // Applies #,##0
                        System.out.println(path.getFileName() + " -> Betrag: " + (isNegative ? "-" : "") + amountStr + " EUR");
                        totalSum += amount;
                    } else {
                        // Write "Not Found" to Excel
                        row.createCell(1).setCellValue("Not Found");
                    }

                    Thread.sleep(1000);
                } catch (IOException | InterruptedException e) {
                    System.err.println("Fehler bei Datei " + path.getFileName() + ": " + e.getMessage());
                    // Write error to Excel
                    Row row = sheet.createRow(rowNum++);
                    row.createCell(0).setCellValue(path.getFileName().toString());
                    row.createCell(1).setCellValue("Error: " + e.getMessage());
                }
            }

            // Write total sum to Excel
            Row totalRow = sheet.createRow(rowNum++);
            totalRow.createCell(0).setCellValue("Total Sum");
            Cell totalCell = totalRow.createCell(1);
            totalCell.setCellValue(totalSum);
            totalCell.setCellStyle(numberStyle); // Applies #,##0

            // Auto-size columns
            sheet.autoSizeColumn(0);
            sheet.autoSizeColumn(1);

            // Write the workbook to a file
            try (FileOutputStream fileOut = new FileOutputStream(excelFilePath)) {
                workbook.write(fileOut);
            }

            System.out.println("\nGesamtsumme: " + String.format("%.2f", totalSum) + " EUR");
            System.out.println("Results written to " + excelFilePath);

        } catch (IOException e) {
            System.err.println("Fehler beim Lesen des Verzeichnisses: " + e.getMessage());
        } finally {
            // Close the workbook
            try {
                workbook.close();
            } catch (IOException e) {
                System.err.println("Fehler beim Schließen des Workbooks: " + e.getMessage());
            }
        }
    }
    private static String extractAmount(String text) {
        // Number: thousand separators + optional decimal part
        String numberOnly = "\\d{1,3}(?:[.,]\\d{3})*(?:[.,]\\d{1,2})?";

        // Case 1: Grand Total — keyword then number, optional € or EUR
        Pattern grandTotalPattern = Pattern.compile(
                "(?i)Grand\\s*Total[\\s\\r\\n]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?"
        );

        // Case 2: Amount — number, optional €, then "Gesamt Netto"
        Pattern gesamtNettoPattern = Pattern.compile(
                "(" + numberOnly + ")\\s*(?:€|EUR)?\\s*(?i)Gesamt\\s*Netto"
        );

        // Case 3: Invoice Amount — e.g., "19% V.A.T. applied to invoice amount 2,080.00 €"
        Pattern invoiceAmountPattern = Pattern.compile(
                "(?i)invoice\\s*amount[\\s\\r\\n]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?"
        );

        // Case 4: Total ex V.A.T. — e.g., "Total ex V.A.T. 2,080.00 €"
        Pattern totalExVatPattern = Pattern.compile(
                "(?i)Total\\s*ex\\s*V\\.?A\\.?T\\.?[\\s\\r\\n]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?"
        );

        // Case 5: Shipping and Handling — e.g., "Shipping and Handling 2,080.00 €"
        Pattern shippingHandlingPattern = Pattern.compile(
                "(?i)Shipping\\s*and\\s*Handling[\\s\\r\\n]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?"
        );

        Matcher m1 = grandTotalPattern.matcher(text);
        if (m1.find()) {
            System.out.println("Matched Grand Total: " + m1.group(1));
            return normalizeNumber(m1.group(1));
        }

        Matcher m2 = gesamtNettoPattern.matcher(text);
        if (m2.find()) {
            System.out.println("Matched Gesamt Netto: " + m2.group(1));
            return normalizeNumber(m2.group(1));
        }

        Matcher m3 = invoiceAmountPattern.matcher(text);
        if (m3.find()) {
            System.out.println("Matched Invoice Amount: " + m3.group(1));
            return normalizeNumber(m3.group(1));
        }

        Matcher m4 = totalExVatPattern.matcher(text);
        if (m4.find()) {
            System.out.println("Matched Total ex V.A.T.: " + m4.group(1));
            return normalizeNumber(m4.group(1));
        }

        Matcher m5 = shippingHandlingPattern.matcher(text);
        if (m5.find()) {
            System.out.println("Matched Shipping and Handling: " + m5.group(1));
            return normalizeNumber(m5.group(1));
        }

        return null;
    }

    private static String normalizeNumber(String raw) {
        System.out.println("Raw number: " + raw);
        // Remove thousand separators
        raw = raw.replaceAll("(?<=\\d)[.,](?=\\d{3}(\\D|$))", "");
        // Replace decimal comma with dot
        raw = raw.replace(',', '.');
        // Remove € or any non-numeric characters except decimal point
        raw = raw.replaceAll("[^0-9.]", "");
        System.out.println("Normalized number: " + raw);
        return raw;
    }
}

*/
/* Diese Version kann die Mitutoyo Gutschrift, aber sonst nicht viel

import java.io.FileOutputStream;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import org.apache.pdfbox.Loader;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class POI_Invoice {

    public static void main(String[] args) {
        String directoryPath = System.getProperty("user.dir"); // Use current working directory
        double totalSum = 0.0;
        String excelFilePath = "invoice_amounts.xlsx"; // Output file

        String[] excludeSubstrings = {"Kny", "8Mylez", "Cargoboard"};
        String[] negativeSubstrings = {"Credit", "Storn"};

        Workbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("Invoice Amounts");
        int rowNum = 0;

        DataFormat dataFormat = workbook.createDataFormat();
        CellStyle numberStyle = workbook.createCellStyle();
        numberStyle.setDataFormat(dataFormat.getFormat("#,##0.00;-#,##0.00"));

        Row headerRow = sheet.createRow(rowNum++);
        headerRow.createCell(0).setCellValue("PDF File Name");
        headerRow.createCell(1).setCellValue("Amount");

        try {
            Path dir = Paths.get(directoryPath);
            for (Path path : (Iterable<Path>) Files.list(dir)::iterator) {
                String fileName = path.getFileName().toString();
                if (!fileName.toLowerCase().endsWith(".pdf")) {
                    continue;
                }

                // Exclude files containing specified substrings
                boolean exclude = false;
                String fileNameLower = fileName.toLowerCase();
                for (String substring : excludeSubstrings) {
                    if (fileNameLower.contains(substring.toLowerCase())) {
                        exclude = true;
                        break;
                    }
                }
                if (exclude) {
                    System.out.println("Skipping file: " + path.getFileName() + " (contains excluded substring)");
                    continue;
                }

                // Determine if amount should be negative
                boolean isNegative = false;
                for (String substring : negativeSubstrings) {
                    if (fileNameLower.contains(substring.toLowerCase())) {
                        isNegative = true;
                        break;
                    }
                }

                try {
                    PDDocument document = Loader.loadPDF(path.toFile());
                    PDFTextStripper pdfStripper = new PDFTextStripper();
                    String pdfText = pdfStripper.getText(document);
                    document.close();

                    Row row = sheet.createRow(rowNum++);
                    row.createCell(0).setCellValue(path.getFileName().toString());

                    String amountStr = extractAmount(pdfText);
                    if (amountStr != null) {
                        double amount = Double.parseDouble(amountStr);
                        if (isNegative) {
                            amount = -amount;
                        }
                        Cell amountCell = row.createCell(1);
                        amountCell.setCellValue(amount);
                        amountCell.setCellStyle(numberStyle);
                        System.out.println(path.getFileName() + " -> Betrag: " + (isNegative ? "-" : "") + amountStr + " EUR");
                        totalSum += amount;
                    } else {
                        row.createCell(1).setCellValue("Not Found");
                    }

                    Thread.sleep(1000);
                } catch (IOException | InterruptedException e) {
                    System.err.println("Fehler bei Datei " + path.getFileName() + ": " + e.getMessage());
                    Row row = sheet.createRow(rowNum++);
                    row.createCell(0).setCellValue(path.getFileName().toString());
                    row.createCell(1).setCellValue("Error: " + e.getMessage());
                }
            }

            // Write total sum to Excel
            Row totalRow = sheet.createRow(rowNum++);
            totalRow.createCell(0).setCellValue("Total Sum");
            Cell totalCell = totalRow.createCell(1);
            totalCell.setCellValue(totalSum);
            totalCell.setCellStyle(numberStyle);

            // Adjust column width
            sheet.autoSizeColumn(0);
            sheet.autoSizeColumn(1);

            try (FileOutputStream fileOut = new FileOutputStream(excelFilePath)) {
                workbook.write(fileOut);
            }

            System.out.println("\nGesamtsumme: " + String.format("%.2f", totalSum) + " EUR");
            System.out.println("Results written to " + excelFilePath);

        } catch (IOException e) {
            System.err.println("Fehler beim Lesen des Verzeichnisses: " + e.getMessage());
        } finally {
            try {
                workbook.close();
            } catch (IOException e) {
                System.err.println("Fehler beim Schließen des Workbooks: " + e.getMessage());
            }
        }
    }

    private static String extractAmount(String text) {
        // Pattern to match numbers (with thousand separators and decimals)
        String numberOnly = "\\d{1,3}(?:[.,]\\d{3})*(?:[.,]\\d{1,2})?";

        // Patterns combining the keyword and capturing the number right after it
        Pattern[] patterns = new Pattern[]{
                Pattern.compile("(?i)Shipping\\s*and\\s*Handling[\\s:\\-]+("+numberOnly+")(?:\\s*(?:€|EUR))?"),
                Pattern.compile("(?i)Grand\\s*Total[\\s\\r\\n]+("+numberOnly+")(?:\\s*(?:€|EUR))?"),
                Pattern.compile("(?i)Gesamt\\s*Netto[\\s\\r\\n]+("+numberOnly+")(?:\\s*(?:€|EUR))?"),
                Pattern.compile("(?i)Invoice\\s*Amount[\\s\\r\\n]+("+numberOnly+")(?:\\s*(?:€|EUR))?"),
                Pattern.compile("(?i)Total\\s*ex\\s*V\\.?A\\.?T\\.?[\\s\\r\\n]+("+numberOnly+")(?:\\s*(?:€|EUR))?")
        };

        for(Pattern pattern : patterns){
            Matcher matcher = pattern.matcher(text);
            if(matcher.find()){
                String found = matcher.group(1);
                if(found != null){
                    return normalizeNumber(found);
                }
            }
        }
        return null;
    }

    private static String normalizeNumber(String raw) {
        // Clean up the number string for parsing as double
        raw = raw.replaceAll("(?<=\\d)[.,](?=\\d{3}(\\D|$))", ""); // Remove thousand separators
        raw = raw.replace(',', '.'); // Change decimal comma to dot
        raw = raw.replaceAll("[^0-9.]", ""); // Remove any other non-numeric chars
        return raw;
    }
}





/*
        import org.apache.pdfbox.pdmodel.PDDocument;
        import org.apache.pdfbox.text.PDFTextStripper;
        import org.apache.pdfbox.Loader;
        import java.io.File;

public class POI_Invoice {
    public static void main(String[] args) throws Exception {
        String pdfFile = "AB.pdf";
        PDDocument document = Loader.loadPDF(new File(pdfFile));
        PDFTextStripper pdfStripper = new PDFTextStripper();
        String text = pdfStripper.getText(document);
        document.close();

        String number = "201,96";
        int startIndex = 0;
        int matchCount = 0;

        // Loop to find all occurrences of the number
        while (startIndex < text.length()) {
            int index = text.indexOf(number, startIndex);
            if (index == -1) {
                break; // No more occurrences found
            }
            matchCount++;
            // Extract up to 30 characters before the number
            int start = index - 30 >= 0 ? index - 30 : 0;
            String preceding = text.substring(start, index).trim();
            System.out.println("Occurrence " + matchCount + " of '" + number + "' is preceded by: " + preceding);
            // Move startIndex past the current occurrence
            startIndex = index + number.length();
        }

        if (matchCount == 0) {
            System.out.println("Number '" + number + "' not found in the PDF.");
        } else {
            System.out.println("Total occurrences of '" + number + "': " + matchCount);
        }
    }
}

*/

/*
import java.io.FileOutputStream;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import org.apache.pdfbox.Loader;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class POI_Invoice {

    public static void main(String[] args) {
        String directoryPath = System.getProperty("user.dir"); // Current directory
        double totalSum = 0.0;
        String excelFilePath = "invoice_amounts.xlsx";

        String[] excludeSubstrings = {"Kny", "8Mylez", "Cargoboard"};
        String[] negativeSubstrings = {"Credit", "Storn"};
        String[] hellaSubstrings = {"Hella", "Storn"};

        Workbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("Invoice Amounts");
        int rowNum = 0;

        DataFormat dataFormat = workbook.createDataFormat();
        CellStyle numberStyle = workbook.createCellStyle();
        numberStyle.setDataFormat(dataFormat.getFormat("#,##0.00;-#,##0.00"));

        Row headerRow = sheet.createRow(rowNum++);
        headerRow.createCell(0).setCellValue("PDF File Name");
        headerRow.createCell(1).setCellValue("Amount");

        try {
            Path dir = Paths.get(directoryPath);
            for (Path path : (Iterable<Path>) Files.list(dir)::iterator) {
                String fileName = path.getFileName().toString();
                if (!fileName.toLowerCase().endsWith(".pdf")) {
                    continue;
                }

                boolean exclude = false;
                String fileNameLower = fileName.toLowerCase();
                for (String substring : excludeSubstrings) {
                    if (fileNameLower.contains(substring.toLowerCase())) {
                        exclude = true;
                        break;
                    }
                }
                if (exclude) {
                    System.out.println("Skipping file: " + path.getFileName() + " (contains excluded substring)");
                    continue;
                }

                boolean useGrandTotal = true;
                for (String substring : hellaSubstrings) {
                    if (fileNameLower.contains(substring.toLowerCase())) {
                        useGrandTotal = false;
                        break;
                    }
                }

                boolean isNegative = false;
                for (String substring : negativeSubstrings) {
                    if (fileNameLower.contains(substring.toLowerCase())) {
                        isNegative = true;
                        break;
                    }
                }

                try {
                    PDDocument document = Loader.loadPDF(path.toFile());
                    PDFTextStripper pdfStripper = new PDFTextStripper();
                    String pdfText = pdfStripper.getText(document);
                    document.close();

                    Row row = sheet.createRow(rowNum++);
                    row.createCell(0).setCellValue(path.getFileName().toString());

                    String amountStr = extractAmount(pdfText);
                    if (amountStr != null) {
                        double amount = Double.parseDouble(amountStr);
                        if (isNegative) {
                            amount = -amount;
                        }
                        Cell amountCell = row.createCell(1);
                        amountCell.setCellValue(amount);
                        amountCell.setCellStyle(numberStyle);
                        System.out.println(path.getFileName() + " -> Betrag: " + (isNegative ? "-" : "") + amountStr + " EUR");
                        totalSum += amount;
                    } else {
                        row.createCell(1).setCellValue("Not Found");
                    }

                    Thread.sleep(1000);
                } catch (IOException | InterruptedException e) {
                    System.err.println("Fehler bei Datei " + path.getFileName() + ": " + e.getMessage());
                    Row row = sheet.createRow(rowNum++);
                    row.createCell(0).setCellValue(path.getFileName().toString());
                    row.createCell(1).setCellValue("Error: " + e.getMessage());
                }
            }

            Row totalRow = sheet.createRow(rowNum++);
            totalRow.createCell(0).setCellValue("Total Sum");
            Cell totalCell = totalRow.createCell(1);
            totalCell.setCellValue(totalSum);
            totalCell.setCellStyle(numberStyle);

            sheet.autoSizeColumn(0);
            sheet.autoSizeColumn(1);

            try (FileOutputStream fileOut = new FileOutputStream(excelFilePath)) {
                workbook.write(fileOut);
            }

            System.out.println("\nGesamtsumme: " + String.format("%.2f", totalSum) + " EUR");
            System.out.println("Results written to " + excelFilePath);

        } catch (IOException e) {
            System.err.println("Fehler beim Lesen des Verzeichnisses: " + e.getMessage());
        } finally {
            try {
                workbook.close();
            } catch (IOException e) {
                System.err.println("Fehler beim Schließen des Workbooks: " + e.getMessage());
            }
        }
    }

    private static String extractAmount(String text, boolean useGrandTotal) {
        String numberOnly = "\\d{1,3}(?:[.,]\\d{3})*(?:[.,]\\d{1,2})?";

        // Patterns capturing number corresponding to keywords - number placed before or after based on case

        if ( useGrandTotal)

        Pattern[] patterns = new Pattern[]{
                Pattern.compile("(?i)Shipping\\s*and\\s*Handling[\\s:\\-]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?"),
                Pattern.compile("(?i)Grand\\s*Total[\\s:\\-]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?"),
                Pattern.compile("(" + numberOnly + ")\\s*(?:€|EUR)?\\s*(?i)Gesamt\\s*Netto"),
                Pattern.compile("(?i)Invoice\\s*Amount[\\s:\\-]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?"),
                Pattern.compile("(?i)Total\\s*ex\\s*V\\.?A\\.?T\\.?[\\s:\\-]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?")
        };
else
          Pattern[] patterns = new Pattern[]{
         Pattern.compile("(?i)Shipping\\s*and\\s*Handling[\\s:\\-]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?"),
         Pattern.compile("(" + numberOnly + ")\\s*(?:€|EUR)?\\s*(?i)Gesamt\\s*Netto"),
         Pattern.compile("(?i)Invoice\\s*Amount[\\s:\\-]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?"),
         Pattern.compile("(?i)Total\\s*ex\\s*V\\.?A\\.?T\\.?[\\s:\\-]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?")
        };


        for (Pattern pattern : patterns) {
            Matcher matcher = pattern.matcher(text);
            if (matcher.find()) {
                String found = matcher.group(1);
                if (found != null) {
                    return normalizeNumber(found);
                }
            }
        }
        return null;
    }

    private static String normalizeNumber(String raw) {
        raw = raw.replaceAll("(?<=\\d)[.,](?=\\d{3}(\\D|$))", "");
        raw = raw.replace(',', '.');
        raw = raw.replaceAll("[^0-9.]", "");
        return raw;
    }
}
*/

import java.io.FileOutputStream;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import org.apache.pdfbox.Loader;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class POI_Invoice {

    public static void main(String[] args) {
        String directoryPath = System.getProperty("user.dir"); // Current directory
        double totalSum = 0.0;
        String excelFilePath = "invoice_amounts.xlsx";

        String[] excludeSubstrings = {"Kny", "8Mylez", "Cargoboard"};
        String[] negativeSubstrings = {"Credit", "Storn"};
        String[] hellaSubstrings = {"Hella", "Storn"};

        Workbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("Invoice Amounts");
        int rowNum = 0;

        DataFormat dataFormat = workbook.createDataFormat();
        CellStyle numberStyle = workbook.createCellStyle();
        numberStyle.setDataFormat(dataFormat.getFormat("#,##0.00;-#,##0.00"));

        Row headerRow = sheet.createRow(rowNum++);
        headerRow.createCell(0).setCellValue("PDF File Name");
        headerRow.createCell(1).setCellValue("Amount");

        try {
            Path dir = Paths.get(directoryPath);
            for (Path path : (Iterable<Path>) Files.list(dir)::iterator) {
                String fileName = path.getFileName().toString();
                if (!fileName.toLowerCase().endsWith(".pdf")) {
                    continue;
                }

                boolean exclude = false;
                String fileNameLower = fileName.toLowerCase();
                for (String substring : excludeSubstrings) {
                    if (fileNameLower.contains(substring.toLowerCase())) {
                        exclude = true;
                        break;
                    }
                }
                if (exclude) {
                    System.out.println("Skipping file: " + path.getFileName() + " (contains excluded substring)");
                    continue;
                }

                boolean useGrandTotal = true;
                for (String substring : hellaSubstrings) {
                    if (fileNameLower.contains(substring.toLowerCase())) {
                        useGrandTotal = false;
                        break;
                    }
                }

                boolean isNegative = false;
                for (String substring : negativeSubstrings) {
                    if (fileNameLower.contains(substring.toLowerCase())) {
                        isNegative = true;
                        break;
                    }
                }

                try {
                    PDDocument document = Loader.loadPDF(path.toFile());
                    PDFTextStripper pdfStripper = new PDFTextStripper();
                    String pdfText = pdfStripper.getText(document);
                    document.close();

                    Row row = sheet.createRow(rowNum++);
                    row.createCell(0).setCellValue(path.getFileName().toString());

                    // Pass useGrandTotal to extractAmount
                    String amountStr = extractAmount(pdfText, useGrandTotal);
                    if (amountStr != null) {
                        double amount = Double.parseDouble(amountStr);
                        if (isNegative) {
                            amount = -amount;
                        }
                        Cell amountCell = row.createCell(1);
                        amountCell.setCellValue(amount);
                        amountCell.setCellStyle(numberStyle);
                        System.out.println(path.getFileName() + " -> Betrag: " + (isNegative ? "-" : "") + amountStr + " EUR");
                        totalSum += amount;
                    } else {
                        row.createCell(1).setCellValue("Not Found");
                    }

                    Thread.sleep(1000);
                } catch (IOException | InterruptedException e) {
                    System.err.println("Fehler bei Datei " + path.getFileName() + ": " + e.getMessage());
                    Row row = sheet.createRow(rowNum++);
                    row.createCell(0).setCellValue(path.getFileName().toString());
                    row.createCell(1).setCellValue("Error: " + e.getMessage());
                }
            }

            Row totalRow = sheet.createRow(rowNum++);
            totalRow.createCell(0).setCellValue("Total Sum");
            Cell totalCell = totalRow.createCell(1);
            totalCell.setCellValue(totalSum);
            totalCell.setCellStyle(numberStyle);

            sheet.autoSizeColumn(0);
            sheet.autoSizeColumn(1);

            try (FileOutputStream fileOut = new FileOutputStream(excelFilePath)) {
                workbook.write(fileOut);
            }

            System.out.println("\nGesamtsumme: " + String.format("%.2f", totalSum) + " EUR");
            System.out.println("Results written to " + excelFilePath);

        } catch (IOException e) {
            System.err.println("Fehler beim Lesen des Verzeichnisses: " + e.getMessage());
        } finally {
            try {
                workbook.close();
            } catch (IOException e) {
                System.err.println("Fehler beim Schließen des Workbooks: " + e.getMessage());
            }
        }
    }

    private static String extractAmount(String text, boolean useGrandTotal) {
        String numberOnly = "\\d{1,3}(?:[.,]\\d{3})*(?:[.,]\\d{1,2})?";

        // Define patterns based on useGrandTotal
        Pattern[] patterns;
        if ( useGrandTotal) {
            patterns = new Pattern[]{
                    Pattern.compile("(?i)Shipping\\s*and\\s*Handling[\\s:\\-]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?"),
                    Pattern.compile("(?i)Grand\\s*Total[\\s:\\-]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?"),
                    Pattern.compile("(" + numberOnly + ")\\s*(?:€|EUR)?\\s*(?i)Gesamt\\s*Netto"),
                    Pattern.compile("(?i)Invoice\\s*Amount[\\s:\\-]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?"),
                    Pattern.compile("(?i)Total\\s*ex\\s*V\\.?A\\.?T\\.?[\\s:\\-]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?")
            };
        } else {
            patterns = new Pattern[]{
                    Pattern.compile("(?i)Shipping\\s*and\\s*Handling[\\s:\\-]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?"),
                    Pattern.compile("(" + numberOnly + ")\\s*(?:€|EUR)?\\s*(?i)Gesamt\\s*Netto"),
                    Pattern.compile("(?i)Invoice\\s*Amount[\\s:\\-]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?"),
                    Pattern.compile("(?i)Total\\s*ex\\s*V\\.?A\\.?T\\.?[\\s:\\-]+(" + numberOnly + ")(?:\\s*(?:€|EUR))?")
            };
        }
/*
        for (Pattern pattern : patterns) {
            Matcher matcher = pattern.matcher(text);
            String lastMatch = null;
            while (matcher.find()) {
                lastMatch = matcher.group(1); // Update lastMatch with each find
            }
            if (lastMatch != null) {
                return normalizeNumber(lastMatch); // Return last match of first successful pattern
            }
        }
        return null;
    }
*/

    for (Pattern pattern : patterns) {
        Matcher matcher = pattern.matcher(text);
        if (matcher.find()) {
            String found = matcher.group(1);
            if (found != null) {
                return normalizeNumber(found);
            }
        }
    }
    return null;
}







    private static String normalizeNumber(String raw) {
        raw = raw.replaceAll("(?<=\\d)[.,](?=\\d{3}(\\D|$))", "");
        raw = raw.replace(',', '.');
        raw = raw.replaceAll("[^0-9.]", "");
        return raw;
    }
}


