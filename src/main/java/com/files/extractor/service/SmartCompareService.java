package com.files.extractor.service;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

import java.util.*;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import com.google.cloud.vision.v1.*;
import com.google.protobuf.ByteString;
@Service
public class SmartCompareService {

    public Map<String, Object> compare(MultipartFile excelFile, MultipartFile pdfFile) throws Exception {

        Map<String, String> pdfData = extractPdfFields(pdfFile);

        if (pdfData.get("MAWB No") == null && pdfData.get("Invoice No") == null) {
            return Map.of(
                    "match", false,
                    "message", "PDF parsing failed",
                    "pdfData", pdfData
            );
        }

        List<Map<String, String>> excelRows = extractExcelRows(excelFile);

        // 🔥 Find matching row using MAWB + HAWB
        Map<String, String> matchedRow = excelRows.stream()
                .filter(row ->
                        safeEquals(row.get("mawb no"), pdfData.get("MAWB No")) &&
                                safeEquals(row.get("hawb no"), pdfData.get("HAWB No"))
                )
                .findFirst()
                .orElse(null);

        // 🔥 If MAWB+HAWB match fails → try invoice match
        if (matchedRow == null) {
            matchedRow = excelRows.stream()
                    .filter(row -> {
                        String thc = row.get("thc receipt no");
                        String invoice = pdfData.get("Invoice No");
                        return thc != null && invoice != null && thc.contains(invoice);
                    })
                    .findFirst()
                    .orElse(null);
        }

// ❌ If still not found → then return error
        if (matchedRow == null) {
            return Map.of(
                    "match", false,
                    "message", "No matching row found in Excel (even after invoice match)",
                    "pdfData", pdfData
            );
        }
        String thcValue = matchedRow.get("thc receipt no");
        String invoiceNo = pdfData.get("Invoice No");

        boolean invoiceMatch = false;

        if (thcValue != null && invoiceNo != null) {
            invoiceMatch = thcValue.contains(invoiceNo);
        }

        List<String> mismatches = new ArrayList<>();
        boolean match = true;

        match &= check("MAWB No", matchedRow.get("mawb no"), pdfData.get("MAWB No"), mismatches);
        match &= check("HAWB No", matchedRow.get("hawb no"), pdfData.get("HAWB No"), mismatches);
        match &= check("BOE No", matchedRow.get("boe no/sb no"), pdfData.get("BOE No"), mismatches);
        match &= checkNumeric("Gross Weight", matchedRow.get("gross weight"), pdfData.get("Gross Weight"), mismatches);

        return Map.of(
                "match", match && invoiceMatch,
                "invoiceMatch", invoiceMatch,
                "mismatches", mismatches,
                "matchedRow", matchedRow,
                "pdfData", pdfData
        );
    }

    // ✅ String comparison
    private boolean check(String field, String excelVal, String pdfVal, List<String> mismatches) {

        if (excelVal == null || pdfVal == null) {
            mismatches.add(field + " missing");
            return false;
        }

        if (!normalize(excelVal).equals(normalize(pdfVal))) {
            mismatches.add(field + " mismatch: Excel=" + excelVal + ", PDF=" + pdfVal);
            return false;
        }

        return true;
    }

    // ✅ Numeric comparison (for weight, amount)
    private boolean checkNumeric(String field, String excelVal, String pdfVal, List<String> mismatches) {
        try {
            double e = Double.parseDouble(excelVal);
            double p = Double.parseDouble(pdfVal);

            if (Math.abs(e - p) > 0.01) {
                mismatches.add(field + " mismatch: Excel=" + excelVal + ", PDF=" + pdfVal);
                return false;
            }

            return true;
        } catch (Exception ex) {
            mismatches.add(field + " invalid number format");
            return false;
        }
    }

    private String normalize(String val) {
        if (val == null) return "";
        return val.trim().replaceAll("\\s+", "").toLowerCase();
    }

    // 📊 Excel Extraction
    private List<Map<String, String>> extractExcelRows(MultipartFile file) throws Exception {

        List<Map<String, String>> rows = new ArrayList<>();

        Workbook workbook = new XSSFWorkbook(file.getInputStream());
        Sheet sheet = workbook.getSheetAt(0);

        // ✅ Row 0 = main header
        Row mainHeader = sheet.getRow(0);

        // ✅ Row 1 = sub header (TN217, TN218...)
        Row subHeader = sheet.getRow(1);

        Map<Integer, String> headers = new HashMap<>();

        for (int i = 0; i < mainHeader.getLastCellNum(); i++) {

            String main = getCellValue(mainHeader.getCell(i));
            String sub = getCellValue(subHeader.getCell(i));

            String finalHeader;

            if (sub != null && !sub.isEmpty()) {
                finalHeader = normalizeHeader(main + " " + sub); // merge both
            } else {
                finalHeader = normalizeHeader(main);
            }

            headers.put(i, finalHeader);
        }

        // ✅ Data starts from row 2
        for (int i = 2; i <= sheet.getLastRowNum(); i++) {

            Row row = sheet.getRow(i);
            if (row == null) continue;

            Map<String, String> rowData = new HashMap<>();

            for (int j = 0; j < row.getLastCellNum(); j++) {

                String header = headers.get(j);
                if (header == null) continue;

                rowData.put(header, getCellValue(row.getCell(j)));
            }
            // ❌ Skip empty rows
            if (rowData.values().stream().allMatch(v -> v == null || v.isEmpty())) {
                continue;
            }

            // ❌ Skip TOTAL / formula rows
            if (rowData.values().stream().anyMatch(v -> v != null && v.contains("SUM("))) {
                continue;
            }

            rows.add(rowData);
        }

        workbook.close();
        return rows;
    }
    private String normalizeHeader(String header) {
        return header == null ? "" :
                header.trim()
                        .toLowerCase()
                        .replace(".", "")
                        .replaceAll("\\s+", " ");
    }

    // 📄 PDF Extraction
    private Map<String, String> extractPdfFields(MultipartFile file) throws Exception {

        String text = extractText(file.getBytes());
        System.out.println("OCR TEXT:\n" + text);
        Map<String, String> data = new HashMap<>();

        data.put("MAWB No", extract(text, "(?i)a[w8]b\\s*no[^0-9]*(\\d+)"));
        data.put("HAWB No", extract(text, "(?i)hawb\\s*no[^0-9]*(\\d+)"));
        data.put("BOE No", extract(text, "(?i)boe\\s*no[^0-9]*(\\d+)"));
        data.put("Gross Weight", extract(text, "(?i)(total|gross)\\s*weight[^0-9]*(\\d+\\.?\\d*)"));
        data.put("Invoice No", extract(text, "(?i)invoice\\s*no[^A-Z0-9]*([A-Z0-9]+)"));

        return data;
    }

    private String extract(String text, String regex) {
        Pattern pattern = Pattern.compile(regex);
        Matcher matcher = pattern.matcher(text);
        return matcher.find() ? matcher.group(1) : null;
    }

    // 📌 Excel Cell Value Handler
    private String getCellValue(Cell cell) {
        if (cell == null) return "";

        switch (cell.getCellType()) {

            case STRING:
                return cell.getStringCellValue().trim();

            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    return cell.getDateCellValue().toString();
                } else {
                    double value = cell.getNumericCellValue();
                    if (value == (long) value) {
                        return String.valueOf((long) value);
                    } else {
                        return String.valueOf(value);
                    }
                }

            case BOOLEAN:
                return String.valueOf(cell.getBooleanCellValue());

            case FORMULA:
                return cell.getCellFormula();

            default:
                return "";
        }
    }

    private boolean safeEquals(String a, String b) {
        if (a == null || b == null) return false;

        a = normalize(a);
        b = normalize(b);

        // remove leading zeros
        a = a.replaceFirst("^0+", "");
        b = b.replaceFirst("^0+", "");

        return a.equals(b);
    }


    public String extractText(byte[] fileBytes) throws Exception {

        Image img = Image.newBuilder()
                .setContent(ByteString.copyFrom(fileBytes))
                .build();

        Feature feat = Feature.newBuilder()
                .setType(Feature.Type.TEXT_DETECTION)
                .build();

        AnnotateImageRequest request =
                AnnotateImageRequest.newBuilder()
                        .addFeatures(feat)
                        .setImage(img)
                        .build();

        try (ImageAnnotatorClient client = ImageAnnotatorClient.create()) {

            BatchAnnotateImagesResponse response =
                    client.batchAnnotateImages(List.of(request));

            return response.getResponses(0).getFullTextAnnotation().getText();
        }
    }
}