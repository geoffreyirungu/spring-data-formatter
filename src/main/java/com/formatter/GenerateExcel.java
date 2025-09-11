package com.formatter;

import java.io.BufferedWriter;
import java.io.FileInputStream;
import java.io.IOException;
import java.io.PrintWriter;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.sql.Connection;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import java.text.ParseException;
import java.text.SimpleDateFormat;
import java.time.Instant;
import java.time.LocalDateTime;
import java.time.ZoneId;
import java.time.format.DateTimeFormatter;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Date;
import java.util.HashMap;
import java.util.HashSet;
import java.util.Iterator;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.stream.Collectors;

import org.apache.commons.csv.CSVFormat;
import org.apache.commons.csv.CSVPrinter;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import com.formatter.FormatterApplication.CsvDetails;
import com.formatter.FormatterApplication.Parent;
import com.formatter.FormatterApplication.PostgresConnection;
import com.formatter.FormatterApplication.CommonCsvDetails;
import com.formatter.FormatterApplication.ConnectionDetails;
import com.github.f4b6a3.ulid.UlidCreator;

import lombok.AllArgsConstructor;
import lombok.NoArgsConstructor;
import lombok.extern.slf4j.Slf4j;

@Slf4j
@AllArgsConstructor
@NoArgsConstructor
public class GenerateExcel {

    private Map<String,CsvDetails> csvDetails;
    private CommonCsvDetails commonCsvDetails;
    private ConnectionDetails connectionDetails;

    private final Map<String, List<List<String>>> sheetDataMap = new HashMap<>();
    private final Map<String, List<String>> sheetHeaderMap = new HashMap<>();
    private final Map<String, Map<String, String>> dbLookupCache = new HashMap<>();
    private final List<ForeignKeyFailure> fkFailures = new ArrayList<>();
    private final Map<String, Map<String, List<Integer>>> parentDuplicateTracker = new HashMap<>();
    private final Map<String, List<SkippedRow>> skippedRowsMap = new HashMap<>();
    private final Map<String, Map<String, Integer>> sheetColumnIndexMap = new HashMap<>();


    public void generateExcelWithFilledForeignKeysV2(){
        String timestamp = LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss"));
        String excelFilePath = commonCsvDetails.getOriginalExcelFilepath();
        String generatedExcelFilename = commonCsvDetails.getCommonExcelPath() + "generated\\generated_" + timestamp + "_" + getGeneratedFilename(excelFilePath) + ".xlsx";

        try (XSSFWorkbook outputWorkbook = new XSSFWorkbook()) {

            for (Map.Entry<String, CsvDetails> entry : csvDetails.entrySet()) {
                String sheetName = entry.getKey();
                try (FileInputStream excelFile = new FileInputStream(excelFilePath)) {
                    readAndCacheSheetDataV2(excelFile, sheetName);
                }
            }

            writeProcessedSheetsV2(outputWorkbook);  // do FK replacement + write

            try (var fileOut = Files.newOutputStream(Paths.get(generatedExcelFilename))) {
                outputWorkbook.write(fileOut);
            }

        } catch (IOException e) {
            log.error("Failed to generate Excel: ", e);
        }

        detectParentSheetDuplicates();
        writeParentDuplicateReport(); 
        writeSkippedRowsReport();
        writeFkFailureReport();
        log.info("Excel written successfully: {}", generatedExcelFilename);
    }



    private void readAndCacheSheetDataV2(FileInputStream excelFile, String sheetName) {
        CsvDetails details = csvDetails.get(sheetName);
        List<String> activeHeader = details.getHeaders();
        List<String> commonHeader = commonCsvDetails.getCommonHeaders();

        try (Workbook inputWorkbook = new XSSFWorkbook(excelFile)) {
            Sheet inputSheet = inputWorkbook.getSheet(sheetName);
            if(inputSheet == null)
                return;
            Iterator<Row> rowIterator = inputSheet.iterator();

            if (!rowIterator.hasNext()) return;

            Row headerRow = rowIterator.next();
            List<Integer> validColumns = returnValidColumns(sheetName, headerRow, activeHeader);
            Map<String, Integer> validColumnsWithIndex = returnValidColumnsAsMap(sheetName, headerRow, activeHeader);
            List<String> headers = Arrays.asList(getHeaders(commonHeader, activeHeader));
            sheetHeaderMap.put(sheetName, headers);
            sheetColumnIndexMap.put(sheetName, validColumnsWithIndex); // Store globally for future lookups

            List<List<String>> rows = new ArrayList<>();
            while (rowIterator.hasNext()) {
                Row inputRow = rowIterator.next();

                List<String> generated = generatedValues();  // [id, created_by, etc.]
                List<String> obtained = obtainedValues(inputRow, validColumns);
                List<String> fullRow = new ArrayList<>(generated);
                fullRow.addAll(obtained);

                rows.add(fullRow);
            }

            sheetDataMap.put(sheetName, rows);


        } catch (IOException e) {
            log.error("Failed reading sheet {}", sheetName, e);
        }
    }

    private void writeProcessedSheetsV2(XSSFWorkbook outputWorkbook) {
        for (Map.Entry<String, List<List<String>>> entry : sheetDataMap.entrySet()) {
            String sheetName = entry.getKey();
            List<List<String>> rows = entry.getValue();
            List<String> headers = sheetHeaderMap.get(sheetName);
            CsvDetails details = csvDetails.get(sheetName);
            List<String> activeHeader = details.getHeaders();
            Set<String> dbKeys = fetchExistingCompositeKeysFromDb(sheetName, activeHeader);
            Map<String, Parent> parentDetails = details.getParentDetails();

            List<List<String>> rowsToWrite = new ArrayList<>();

            for (int rowIndex = 0; rowIndex < rows.size(); rowIndex++) {
                List<String> row = new ArrayList<>(rows.get(rowIndex));
                List<String> resolvedRow = new ArrayList<>(row);

                // Phase 1: Resolve foreign keys
                for (int colIndex = 0; colIndex < headers.size(); colIndex++) {
                    String header = headers.get(colIndex);
                    String value = resolvedRow.get(colIndex);

                    if (parentDetails != null && parentDetails.containsKey(header)) {
                        value = resolveForeignKey(
                            sheetName, rowIndex, resolvedRow, headers, header,
                            parentDetails.get(header)
                        );
                        resolvedRow.set(colIndex, value);
                    }
                }

                // Phase 2: Build composite key from resolved row
                String compositeKey = buildCompositeKeyFromRow(sheetName, resolvedRow, headers, activeHeader);

                if ("subprocess".equals(sheetName)) {
                    log.info("Composite Key: {}", compositeKey);
                }

                if (dbKeys.contains(compositeKey)) {
                    log.info("🛑 Skipping row {} in sheet '{}' — already exists in DB", rowIndex + 2, sheetName);
                    skippedRowsMap
                        .computeIfAbsent(sheetName, k -> new ArrayList<>())
                        .add(new SkippedRow(rowIndex + 2, compositeKey));
                    continue;
                }

                rowsToWrite.add(resolvedRow);
            }

            // 🧠 Skip writing sheet if there are no rows to write
            if (rowsToWrite.isEmpty()) {
                log.info("📭 Skipping sheet '{}' — all rows already exist in DB (only headers present)", sheetName);
                continue;
            }

            // ✅ Write sheet: header + data
            Sheet outSheet = outputWorkbook.createSheet(sheetName);
            writeHeaderRow(outSheet, headers);

            int outputRowIndex = 1;
            for (List<String> resolvedRow : rowsToWrite) {
                Row outRow = outSheet.createRow(outputRowIndex++);
                for (int colIndex = 0; colIndex < headers.size(); colIndex++) {
                    outRow.createCell(colIndex).setCellValue(resolvedRow.get(colIndex));
                }
            }

            log.info("✅ Finished writing sheet: {}", sheetName);
        }
    }


    private String buildCompositeKeyFromRow(
        String sheetName,
        List<String> row,
        List<String> allHeaders,
        List<String> activeHeaders
    ) {
        if (row == null || allHeaders == null || activeHeaders == null) {
            throw new IllegalArgumentException("Arguments cannot be null.");
        }

        if (allHeaders.size() != row.size()) {
            log.warn("Header and row size mismatch in sheet '{}'. Headers: {}, Row size: {}", sheetName, allHeaders.size(), row.size());
        }

        Map<String, String> rowMap = new HashMap<>();
        for (int i = 0; i < allHeaders.size(); i++) {
            String header = allHeaders.get(i);
            String value = i < row.size() ? row.get(i) : "";
            rowMap.put(header, value);
        }

        List<String> keyParts = new ArrayList<>();
        for (String header : activeHeaders) {
            String value = rowMap.getOrDefault(header, "");
            value = normalizeBooleanValue(value);
            value = normalizeDateValue(value);
            keyParts.add(value);
        }

        return String.join("|", keyParts);
    }

    private String normalizeBooleanValue(String value) {
        if (value == null) return "";

        String trimmed = value.trim().toLowerCase();
        switch (trimmed) {
            case "true":
                return "t";
            case "false":
                return "f";
            default:
                return value; // return as-is if not a boolean
        }
    }

    private String normalizeDateValue(String value) {
        if (value == null) {
            return "";
        }

        // Try parsing the date string (e.g., "Sun Jan 14 00:00:00 EAT 2024")
        try {
            SimpleDateFormat inputFormat = new SimpleDateFormat("EEE MMM dd HH:mm:ss z yyyy");
            SimpleDateFormat outputFormat = new SimpleDateFormat("yyyy-MM-dd");

            Date date = inputFormat.parse(value.trim());
            return outputFormat.format(date);
        } catch (ParseException e) {
            // If parsing fails, just return the value as-is (it might not be a date)
            return value;
        }
    }




/* 
    private String buildCompositeKeyFromRow(List<String> row, List<String> allHeaders, List<String> activeHeaders) {
        List<String> keyParts = new ArrayList<>();
        for (String header : activeHeaders) {
            int idx = allHeaders.indexOf(header);
            String val = row.get(idx) != null ? row.get(idx) : "";
            keyParts.add(val);
        }
        return String.join("|", keyParts);
    }*/

    private Set<String> fetchExistingCompositeKeysFromDb(String tableName, List<String> columns) {
        Set<String> keys = new HashSet<>();
        String schema = connectionDetails.getDbSchema();
        String columnList = String.join(", ", columns);
        String sql = String.format("SELECT %s FROM %s.%s", columnList, schema, tableName);

        try (Connection connection = PostgresConnection.connect();
            Statement stmt = connection.createStatement();
            ResultSet rs = stmt.executeQuery(sql)) {
            while (rs.next()) {
                List<String> parts = new ArrayList<>();
                for (String col : columns) {
                    String val = rs.getString(col);
                    parts.add(val != null ? val : "");
                }
                keys.add(String.join("|", parts));
            }
        } catch (SQLException e) {
            log.error("DB existence check failed for {}: {}", tableName, e.getMessage(), e);
        }
        if(tableName == "subprocess"){
            log.info("subprocess composite keys: {}",columns);
            keys.forEach(key -> {
                log.info(key);
            });
        }
        return keys;
    }

    private void writeSkippedRowsReport() {
        if (skippedRowsMap.isEmpty()) {
            log.info("✅ No skipped rows found; no report generated.");
            return;
        }

        Path outputPath = Paths.get(commonCsvDetails.getCommonCsvPath(), "skipped_rows_report.csv");

        try (BufferedWriter writer = Files.newBufferedWriter(outputPath)) {
            writer.write("Sheet,RowNumber,RowData");
            writer.newLine();

            for (Map.Entry<String, List<SkippedRow>> entry : skippedRowsMap.entrySet()) {
                String sheetName = entry.getKey();
                List<SkippedRow> skippedRows = entry.getValue();

                for (SkippedRow skippedRow : skippedRows) {
                    int rowNumber = skippedRow.getRowNumber();
                    String row = skippedRow.getRowData();

                    writer.write(sheetName + "," + rowNumber + "," + row);
                    writer.newLine();
                }
            }

            log.info("📝 Skipped rows report written to {}", outputPath);
        } catch (IOException e) {
            log.error("Failed to write skipped rows report", e);
        }
    }


    private void writeHeaderRow(Sheet sheet, List<String> headers) {
        Row headerRow = sheet.createRow(0);
        for (int i = 0; i < headers.size(); i++) {
            headerRow.createCell(i).setCellValue(headers.get(i));
        }
    }

    private String resolveForeignKey(
        String sheetName,
        int rowIndex,
        List<String> row,
        List<String> headers,
        String header,
        Parent parent
    ) {
        String value = row.get(headers.indexOf(header));
        String parentSheetName = parent.getName();
        List<String> fkColumns = parent.getColumns();
        List<List<String>> parentRows = sheetDataMap.get(parentSheetName);
        List<String> parentHeaders = sheetHeaderMap.get(parentSheetName);

        String lookupKey;
        String resolvedId = null;

        if (value != null && !value.isEmpty()) {
            lookupKey = value;

            // ✅ 1. Try from DB first
            resolvedId = tryResolveFromDb(parentSheetName, fkColumns, lookupKey);

            // 🔁 2. Fall back to sheet data
            if (resolvedId == null) {
                resolvedId = tryResolveDirectlyFromParent(value, fkColumns, parentRows, parentHeaders);
            }

        } else {
            List<String> childKeyParts = new ArrayList<>();
            for (String fkCol : fkColumns) {
                int idx = headers.indexOf(fkCol);
                if (idx == -1) {
                    log.error("❌ Missing child FK column '{}' in sheet '{}' when searching for {} and value '{}'", fkCol, sheetName, header, value);
                    fkFailures.add(new ForeignKeyFailure(sheetName, rowIndex + 2, header, "Missing column: " + fkCol, parentSheetName));
                    return value;
                }
                childKeyParts.add(row.get(idx));
            }

            lookupKey = String.join("|", childKeyParts);

            // ✅ 1. Try from DB first
            resolvedId = tryResolveFromDb(parentSheetName, fkColumns, lookupKey);

            // 🔁 2. Fall back to in-memory sheet
            if (resolvedId == null) {
                resolvedId = tryResolveCompositeFromParent(
                    lookupKey, fkColumns, parentRows, parentHeaders,
                    sheetName, parentSheetName, rowIndex, header
                );
            }
        }

        if (resolvedId == null) {
            fkFailures.add(new ForeignKeyFailure(sheetName, rowIndex + 2, header, lookupKey, parentSheetName));
            log.warn("❌ FK unresolved for '{}': '{}' not found in parent '{}'", header, lookupKey, parentSheetName);
            return value;
        }

        return resolvedId;
    }


    private String tryResolveDirectlyFromParent(String value, List<String> fkColumns, List<List<String>> parentRows, List<String> parentHeaders) {
        if (parentRows == null || parentHeaders == null) return null;

        int parentColIndex = parentHeaders.indexOf(fkColumns.get(0));
        if (parentColIndex == -1) return null;

        for (List<String> parentRow : parentRows) {
            if (value.equals(parentRow.get(parentColIndex))) {
                return parentRow.get(0);
            }
        }
        return null;
    }

    private String tryResolveCompositeFromParent(
        String lookupKey,
        List<String> fkColumns,
        List<List<String>> parentRows,
        List<String> parentHeaders,
        String sheetName,
        String parentSheetName,
        int rowIndex,
        String header
    ) {
        if (parentRows == null || parentHeaders == null) return null;

        for (List<String> parentRow : parentRows) {
            List<String> parentKeyParts = new ArrayList<>();

            for (String fkCol : fkColumns) {
                int parentColIndex = parentHeaders.indexOf(fkCol);
                if (parentColIndex != -1) {
                    parentKeyParts.add(parentRow.get(parentColIndex));
                } else {
                    log.error("❌ Missing parent FK column '{}' in sheet '{}'", fkCol, parentSheetName);
                    fkFailures.add(new ForeignKeyFailure(sheetName, rowIndex + 2, header, "Missing column: " + fkCol, parentSheetName));
                    return null;
                }
            }

            String parentKey = String.join("|", parentKeyParts);
            if (lookupKey.equals(parentKey)) {
                return parentRow.get(0);
            }
        }
        return null;
    }

    private String tryResolveFromDb(String parentSheetName, List<String> fkColumns, String lookupKey) {
        String cacheKey = parentSheetName + "::" + String.join("|", fkColumns);
        Map<String, String> dbMap = dbLookupCache.computeIfAbsent(
            cacheKey,
            key -> fetchFkMapFromDbV2(parentSheetName, fkColumns)
        );
        //log.info("Key {}; dbMap: {}",cacheKey,dbMap);
        String resolvedId = dbMap.get(lookupKey);
        if (resolvedId != null) {
            log.info("DB FK resolved: {} → {} in {}", lookupKey, resolvedId, parentSheetName);
        }
        return resolvedId;
    }


    private void writeFkFailureReport() {
        if (fkFailures.isEmpty()) {
            log.info("✅ No foreign key lookup failures detected.");
            return;
        }

        Path reportPath = Paths.get(commonCsvDetails.getCommonCsvPath(), "fk_resolution_report.csv");

        try (BufferedWriter writer = Files.newBufferedWriter(reportPath)) {
            writer.write("Sheet,Row,Column,Unresolved Value,Expected Parent Sheet");
            writer.newLine();
            for (ForeignKeyFailure failure : fkFailures) {
                writer.write(failure.toString());
                writer.newLine();
            }
            log.warn("⚠️ Foreign key resolution issues found! Report saved at {}", reportPath);
        } catch (IOException e) {
            log.error("Failed to write FK resolution report", e);
        }
    }

    private void writeParentDuplicateReport() {
        List<String> duplicateLines = new ArrayList<>();

        for (Map.Entry<String, Map<String, List<Integer>>> entry : parentDuplicateTracker.entrySet()) {
            String[] parts = entry.getKey().split("::");
            String parentSheet = parts[0];
            String columns = parts.length > 1 ? parts[1] : "";

            for (Map.Entry<String, List<Integer>> keyEntry : entry.getValue().entrySet()) {
                List<Integer> rows = keyEntry.getValue();
                if (rows.size() > 1) {
                    String line = String.format(
                        "%s,%s,%s,%s",
                        parentSheet,
                        columns,
                        keyEntry.getKey(),
                        rows.stream().map(String::valueOf).collect(Collectors.joining("|"))
                    );
                    duplicateLines.add(line);
                }
            }
        }

        if (!duplicateLines.isEmpty()) {
            Path outputPath = Paths.get(commonCsvDetails.getCommonCsvPath(), "duplicate_fk_report.csv");

            try (PrintWriter writer = new PrintWriter(Files.newBufferedWriter(outputPath))) {
                writer.println("Parent Sheet,Columns,Duplicate Key,Row Numbers");
                for (String line : duplicateLines) {
                    writer.println(line);
                }
                log.info("⚠️ Parent duplicates found! report saved at: {}", outputPath);
            } catch (IOException e) {
                log.error("Failed to write parent duplicate report", e);
            }
        } else {
            log.info("✅ No parent FK duplicates found; no report written.");
        }
    }

    private void detectParentSheetDuplicates() {
        Set<String> allParentSheets = new HashSet<>();

        // Step 1: Gather all parent sheet names referenced
        for (CsvDetails details : csvDetails.values()) {
            Map<String, Parent> parentDetails = details.getParentDetails();
            if (parentDetails == null) continue;

            for (Parent parent : parentDetails.values()) {
                allParentSheets.add(parent.getName());
            }
        }

        for (String parentSheet : allParentSheets) {
            List<List<String>> rows = sheetDataMap.get(parentSheet);
            List<String> headers = sheetHeaderMap.get(parentSheet);

            // Step 2: Collect all FK column sets referencing this parent sheet
            Set<List<String>> referencedFkColumns = new HashSet<>();

            for (CsvDetails details : csvDetails.values()) {
                Map<String, Parent> parentDetails = details.getParentDetails();
                if (parentDetails == null) continue;

                for (Parent parent : parentDetails.values()) {
                    if (parent.getName().equals(parentSheet)) {
                        referencedFkColumns.add(parent.getColumns());
                    }
                }
            }

            if (referencedFkColumns.isEmpty()) {
                continue; // No FK points to this sheet — skip
            }

            for (List<String> fkCols : referencedFkColumns) {
                String trackerKey = parentSheet + "::" + String.join("|", fkCols);
                Map<String, List<Integer>> keyToRows = new HashMap<>();

                if (rows != null && headers != null) {
                    // ✅ In-memory parent sheet
                    for (String fkCol : fkCols) {
                        if (!headers.contains(fkCol)) {
                            String error = "⚠️ Column '"+fkCol+"' not found in parent sheet '"+parentSheet+"', in FK set: "+fkCols;
                            log.warn(error);
                            throw new RuntimeException(error);
                        }
                    }

                    for (int rowIdx = 0; rowIdx < rows.size(); rowIdx++) {
                        List<String> row = rows.get(rowIdx);
                        List<String> keyParts = new ArrayList<>();

                        for (String fkCol : fkCols) {
                            int colIndex = headers.indexOf(fkCol);
                            keyParts.add(row.get(colIndex)); // Already validated
                        }

                        String compositeKey = String.join("|", keyParts);
                        keyToRows.computeIfAbsent(compositeKey, k -> new ArrayList<>()).add(rowIdx + 2);
                    }
                } else {
                    // ✅ DB fallback
                    log.info("📡 Parent sheet '{}' not found in memory. Attempting DB fallback for duplicate detection", parentSheet);
                    Map<String, List<String>> dbMap = fetchFkMapWithDuplicatesFromDb(parentSheet, fkCols);

                    int fakeRow = 2;
                    for (Map.Entry<String, List<String>> entry : dbMap.entrySet()) {
                        String key = entry.getKey();
                        List<String> ids = entry.getValue();

                        if (ids.size() > 1) {
                            List<Integer> fakeRows = new ArrayList<>();
                            for (int i = 0; i < ids.size(); i++) {
                                fakeRows.add(fakeRow++);
                            }
                            keyToRows.put(key, fakeRows);
                        }
                    }

                }

                if (!keyToRows.isEmpty()) {
                    parentDuplicateTracker.put(trackerKey, keyToRows);
                }
            }
        }
    }

    private Map<String, List<String>> fetchFkMapWithDuplicatesFromDb(String tableName, List<String> columns) {
        String schema = connectionDetails.getDbSchema();
        Map<String, List<String>> map = new HashMap<>();
        String columnList = String.join(", ", columns);
        String sql = String.format("SELECT id, %s FROM %s.%s", columnList, schema, tableName);

        try (Connection connection = PostgresConnection.connect();
            Statement stmt = connection.createStatement();
            ResultSet rs = stmt.executeQuery(sql)) {

            while (rs.next()) {
                String id = rs.getString("id");

                List<String> keyParts = new ArrayList<>();
                for (String col : columns) {
                    keyParts.add(rs.getString(col));
                }

                String compositeKey = String.join("|", keyParts);
                map.computeIfAbsent(compositeKey, k -> new ArrayList<>()).add(id);  // ✅ Add, not replace
            }

            log.info("Loaded {} composite keys from table '{}'", map.size(), tableName);
        } catch (SQLException e) {
            log.error("Failed to fetch duplicate-aware FK data from {}: {}", tableName, e.getMessage(), e);
        }

        return map;
    }



    private Map<String, String> fetchFkMapFromDbV2(String tableName, List<String> columns) {
        String schema = connectionDetails.getDbSchema();
        Map<String, String> map = new HashMap<>();
        String columnList = String.join(", ", columns);
        String sql = String.format("SELECT id, %s FROM %s.%s", columnList, schema, tableName);

        try (Connection connection = PostgresConnection.connect();
            Statement stmt = connection.createStatement();
            ResultSet rs = stmt.executeQuery(sql)) {

            while (rs.next()) {
                String id = rs.getString("id");

                // Composite key: join values with a separator
                List<String> keyParts = new ArrayList<>();
                for (String col : columns) {
                    keyParts.add(rs.getString(col));
                }

                String compositeKey = String.join("|", keyParts);
                map.put(compositeKey, id);
            }

            log.info("Loaded {} FK entries from database table {}", map.size(), tableName);
        } catch (SQLException e) {
            log.error("Failed to fetch FK data from {}: {}", tableName, e.getMessage(), e);
        }

        return map;
    }



    public void generateExcel(){
        // Format the current date and time
        DateTimeFormatter formatter = DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss");
        String timestamp = LocalDateTime.now().format(formatter);

        String excelFilePath = commonCsvDetails.getOriginalExcelFilepath();
        String excelPath = commonCsvDetails.getCommonExcelPath();
        String generatedExcelFilename = excelPath + "generated\\generated_"+ timestamp +"_" +getGeneratedFilename(excelFilePath)+ ".xlsx";

        try (XSSFWorkbook outputWorkbook = new XSSFWorkbook()) {
            for (Map.Entry<String, CsvDetails> entry : csvDetails.entrySet()) {
                String sheetName = entry.getKey();
                try (FileInputStream excelFile = new FileInputStream(excelFilePath)) {
                    writeToOutputExcel(excelFile, sheetName, outputWorkbook);
                }
            }

            // Save the final Excel file
            try (var fileOut = Files.newOutputStream(Paths.get(generatedExcelFilename))) {
                outputWorkbook.write(fileOut);
                log.info("Excel written successfully: {}", generatedExcelFilename);
            }

        } catch (IOException e) {
            log.error("Failed to generate Excel: ", e);
        }
    }

    public void generateCsv(){
        String excelFilePath = commonCsvDetails.getOriginalExcelFilepath();
        for (Map.Entry<String, CsvDetails> entry : csvDetails.entrySet()) {
            String sheetName = entry.getKey();
            try (FileInputStream excelFile = new FileInputStream(excelFilePath)) {
                writeToCsv(excelFile, sheetName);
            } catch (IOException e) {
                log.error("Failed to process sheet '{}': {}", sheetName, e.getMessage());
                e.printStackTrace();
            }
        }
    }

    private void writeToOutputExcel(FileInputStream excelFile, String sheetName, XSSFWorkbook outputWorkbook) {
		CsvDetails details = csvDetails.get(sheetName);
		List<String> activeHeader = details.getHeaders();
        List<String> commonHeader = commonCsvDetails.getCommonHeaders();

		try (Workbook inputWorkbook = new XSSFWorkbook(excelFile)) {
			Sheet inputSheet = inputWorkbook.getSheet(sheetName);
			Iterator<Row> rowIterator = inputSheet.iterator();

			// Skip input header row
			if (!rowIterator.hasNext()) {
				log.warn("Sheet {} is empty!", sheetName);
				return;
			}
			Row headerRow = rowIterator.next();

			List<Integer> validColumns = returnValidColumns(sheetName, headerRow, activeHeader);

			// Create new output sheet
			Sheet outputSheet = outputWorkbook.createSheet(sheetName);

			// Write header
			Row outHeader = outputSheet.createRow(0);
			List<String> finalHeaders = Arrays.asList(getHeaders(commonHeader, activeHeader));
			for (int i = 0; i < finalHeaders.size(); i++) {
				outHeader.createCell(i).setCellValue(finalHeaders.get(i));
			}

			// Write data rows
			int rowIndex = 1;
			while (rowIterator.hasNext()) {
				Row inputRow = rowIterator.next();

				List<String> generatedValues = generatedValues();
				List<String> obtainedValues = obtainedValues(inputRow, validColumns);
				List<String> fullRow = new ArrayList<>(generatedValues);
				fullRow.addAll(obtainedValues);

				Row outRow = outputSheet.createRow(rowIndex++);
				for (int i = 0; i < fullRow.size(); i++) {
					outRow.createCell(i).setCellValue(fullRow.get(i));
				}
			}

			log.info("Sheet written: {}", sheetName);

		} catch (IOException e) {
			log.error("Error while processing sheet '{}': {}", sheetName, e.getMessage());
		}
	}


	private void writeToCsv(FileInputStream excelFile,String sheetName){
		CsvDetails details = csvDetails.get(sheetName);
		String outputCsvFile = details.getFilepath();
		List<String> activeHeader = details.getHeaders();
        List<String> commonHeader = commonCsvDetails.getCommonHeaders();
        String csvPath = commonCsvDetails.getCommonCsvPath();
		outputCsvFile = csvPath+outputCsvFile;


		try (Workbook workbook = new XSSFWorkbook(excelFile);
			BufferedWriter writer = Files.newBufferedWriter(Paths.get(outputCsvFile));
			CSVPrinter printer = new CSVPrinter(writer,
			CSVFormat.DEFAULT.builder().setHeader(getHeaders(commonHeader,activeHeader)).get())) {

			Sheet sheet = workbook.getSheet(sheetName);

			Iterator<Row> rowIterator = sheet.iterator();
			Row row = null;

			// Skip header row (assuming first row is headers)
			if (rowIterator.hasNext()) {
				row = rowIterator.next();
			}

			List<Integer> validColumns = returnValidColumns(sheetName, row, activeHeader);

			while (rowIterator.hasNext()) {
				row = rowIterator.next();

				List<String> generatedValues = generatedValues();
				List<String> obtainedValues = obtainedValues(row, validColumns);

				// Write to CSV
				Object[] csvRow = getHeaders(generatedValues, obtainedValues);
				printer.printRecord(csvRow);
			}

			log.info("CSV written successfully: {}",outputCsvFile);

		} catch (IOException e) {
			log.error("Error {} while processing sheet: {}",e.getMessage(), sheetName);
			e.printStackTrace();
		}
	}

	private List<String> generatedValues(){
		ZoneId zone = ZoneId.of("Africa/Nairobi");
		// Formatter matching Postgres format: yyyy-MM-dd HH:mm:ss.SSSSSS+03
		DateTimeFormatter postgresFormatter = DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm:ss.SSSSSSX");

		String id = UlidCreator.getUlid().toLowerCase();
		String createdBy = null;
		String createdDate = postgresFormatter.format(Instant.now().atZone(zone));
		String updatedDate = null;
		String updatedBy = null;
		String deleted = "false";
		String version = "1";

		List<String> list = new ArrayList<>();
		list.add(id);
		list.add(createdBy);  
		list.add(createdDate);
		list.add(updatedDate);
		list.add(updatedBy);
		list.add(deleted);
		list.add(version);
		return list;
	}

	private List<String> obtainedValues(Row row, List<Integer> validColumns){
		List<String> values = new ArrayList<>();

		for(int i=0;i<validColumns.size();i++){
			Cell cell = row.getCell(validColumns.get(i));
			String cellValue = (cell == null) ? null : getCellValueAsString(cell).trim();
			values.add(cellValue);
           //log.info("Cell value: {}",cellValue);
		}
		return values;
	}

    /**
    * Returns a mapping of expected header names to their column indices in the given row.
    */
    private Map<String, Integer> returnValidColumnsAsMap(String sheetName, Row row, List<String> expectedHeaders) {
        Map<String, Integer> columnMap = new LinkedHashMap<>(); // maintains order of expectedHeaders

        if (row == null) {
            log.info("There are no rows in sheet '{}'.", sheetName);
            return columnMap;
        }

        Map<String, Integer> foundHeaders = new LinkedHashMap<>();
        Set<String> unexpectedHeaders = new HashSet<>();
        Map<String, Integer> headerCounts = new HashMap<>();

        // Step 1: Identify string-type headers in the header row
        for (int i = 0; i < row.getLastCellNum(); i++) {
            Cell cell = row.getCell(i);
            if (cell != null && cell.getCellType().toString().equals("STRING")) {
                String cellValue = cell.getStringCellValue().trim();
                if (!cellValue.isEmpty()) {
                    headerCounts.put(cellValue, headerCounts.getOrDefault(cellValue, 0) + 1);
                    if (expectedHeaders.contains(cellValue)) {
                        foundHeaders.putIfAbsent(cellValue, i);
                    } else {
                        unexpectedHeaders.add(cellValue);
                    }
                }
            }
        }

        // Step 2: Check for duplicates
        List<String> duplicateHeaders = headerCounts.entrySet().stream()
                .filter(entry -> entry.getValue() > 1)
                .map(Map.Entry::getKey)
                .collect(Collectors.toList());

        if (!duplicateHeaders.isEmpty()) {
            throw new RuntimeException(String.format("Sheet '%s' contains duplicate headers: %s", sheetName, duplicateHeaders));
        }

        // Step 3: Check for unexpected headers
        if (!unexpectedHeaders.isEmpty()) {
            throw new RuntimeException(String.format("Sheet '%s' contains unexpected headers: %s", sheetName, unexpectedHeaders));
        }

        // Step 4: Match column order to expected headers
        for (String header : expectedHeaders) {
            if (foundHeaders.containsKey(header)) {
                columnMap.put(header, foundHeaders.get(header));
            }
        }

        // Step 5: Ensure all expected headers are present
        if (columnMap.size() < expectedHeaders.size()) {
            List<String> foundHeaderNames = new ArrayList<>(foundHeaders.keySet());
            log.info("Not all columns found in sheet '{}': columns found are {}. Expected columns are {}",
                    sheetName, foundHeaderNames, expectedHeaders);
            throw new RuntimeException("Not all expected columns were found in sheet: " + sheetName);
        }

        // Final logging
        log.info("Valid columns in sheet '{}': {}", sheetName, columnMap);

        return columnMap;
    }


    private List<Integer> returnValidColumns(String sheetName, Row row, List<String> expectedHeaders) {
        List<Integer> columnIndices = new ArrayList<>();

        if (row == null) {
            log.info("There are no rows in sheet '{}'.", sheetName);
            return columnIndices;
        }

        Map<String, Integer> foundHeaders = new LinkedHashMap<>(); // maintains order
        Set<String> unexpectedHeaders = new HashSet<>();
        Map<String, Integer> headerCounts = new HashMap<>(); // to track duplicates

        // Step 1: Identify all string-type headers in the row
        for (int i = 0; i < row.getLastCellNum(); i++) {
            Cell cell = row.getCell(i);
            if (cell != null && cell.getCellType().toString().equals("STRING")) {
                String cellValue = cell.getStringCellValue().trim();
                if (!cellValue.isEmpty()) {
                    headerCounts.put(cellValue, headerCounts.getOrDefault(cellValue, 0) + 1);
                    if (expectedHeaders.contains(cellValue)) {
                        // Only keep the first occurrence in foundHeaders
                        foundHeaders.putIfAbsent(cellValue, i);
                    } else {
                        unexpectedHeaders.add(cellValue);
                    }
                }
            }
        }

        // Step 2: Validate for duplicate headers
        List<String> duplicateHeaders = headerCounts.entrySet().stream()
                .filter(entry -> entry.getValue() > 1)
                .map(Map.Entry::getKey)
                .collect(Collectors.toList());

        if (!duplicateHeaders.isEmpty()) {
            throw new RuntimeException(String.format("Sheet '%s' contains duplicate headers: %s", sheetName, duplicateHeaders));
        }

        // Step 3: Validate against unexpected headers
        if (!unexpectedHeaders.isEmpty()) {
            throw new RuntimeException(String.format("Sheet '%s' contains unexpected headers: %s", sheetName, unexpectedHeaders));
        }

        // Step 4: Match column order to expected headers
        for (String header : expectedHeaders) {
            if (foundHeaders.containsKey(header)) {
                columnIndices.add(foundHeaders.get(header));
            }
        }

        // Step 5: Validate all expected headers were found
        if (columnIndices.size() < expectedHeaders.size()) {
            List<String> foundHeaderNames = new ArrayList<>(foundHeaders.keySet());
            log.info("Not all columns found in sheet '{}': columns found are {}. And all expected columns are {}",
                    sheetName, foundHeaderNames, expectedHeaders);
            throw new RuntimeException("Not all expected columns were found in sheet: " + sheetName);
        }

        // Final logging
        log.info("Valid column indices in sheet '{}': {}", sheetName, columnIndices);
        log.info("Corresponding header values (in order): {}", expectedHeaders);

        return columnIndices;
    }
	

	// Helper method to convert cell value to String
    private static String getCellValueAsString(Cell cell) {
        //log.info("Cell type: {}",cell.getCellType());
        switch (cell.getCellType()) {
            case STRING:
                return cell.getStringCellValue().replace("–","-");
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    return cell.getDateCellValue().toString();
                } else {
                    return String.valueOf(cell.getNumericCellValue()).replace(".0","");
                }
            case BOOLEAN:
                return String.valueOf(cell.getBooleanCellValue());
            case BLANK:
                return "";
            default:
                return "";
        }
    }

	private String getGeneratedFilename(String originalFilename){
		 // Use Path to get just the filename
        Path path = Paths.get(originalFilename);
        String filenameWithExt = path.getFileName().toString(); 

        // Strip extension
        int dotIndex = filenameWithExt.lastIndexOf('.');
        return (dotIndex == -1) ? filenameWithExt : filenameWithExt.substring(0, dotIndex);
	}


	private String[] getHeaders(List<String> headers1, List<String> headers2) {
		List<String> combined = new ArrayList<>(headers1);
		combined.addAll(headers2);
		return combined.toArray(new String[0]);
	}

}
