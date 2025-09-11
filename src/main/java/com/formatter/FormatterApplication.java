package com.formatter;

import java.io.BufferedWriter;
import java.io.File;
import java.io.FileReader;
import java.io.FileWriter;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.nio.file.StandardCopyOption;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import java.util.ArrayList;
import java.util.Collections;
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.stream.Collectors;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.postgresql.PGConnection;
import org.springframework.boot.CommandLineRunner;
import org.springframework.boot.SpringApplication;
import org.springframework.boot.autoconfigure.SpringBootApplication;
import org.springframework.context.annotation.Bean;


import lombok.AllArgsConstructor;
import lombok.Data;
import lombok.NoArgsConstructor;
import lombok.extern.slf4j.Slf4j;

@Slf4j
@SpringBootApplication
public class FormatterApplication{

	private final String excelFilePath = "D:\\code\\spring\\spring-data-formatter\\src\\main\\resources\\excel\\original\\tables.xlsx";
	private final String csvPath = "D:\\code\\spring\\spring-data-formatter\\src\\main\\resources\\csv\\generated";

	private final String excelPath = "src\\main\\resources\\excel\\";
	private final String generatedExcelFilepath = "src\\main\\resources\\excel\\generated\\generated_20250911_191415_tables.xlsx";
	private final String processedExcelDirectory = "src\\main\\resources\\excel\\processed";
	private final String schema = "clean_ept";

	private final List<String> commonHeader = List.of("id", "created_by", "created_date", "updated_date", "updated_by","deleted","version");
	private final List<String> processHeader = List.of("name","description");
	private final List<String> businessUnitHeader = List.of("unit_name","description");
	private final List<String> phaseHeader = List.of("name","description");
	private final List<String> solutionTypeHeader = List.of("name","description");
	private final List<String> focusAreaHeader = List.of("area_name","area_description");
	private final List<String> userHeader = List.of("first_name","last_name","email");
	private final List<String> keyFindingHeader = List.of("name","description");
	private final List<String> subprocessSubdimensionHeader = List.of("subprocess_id","subdimension_id","subdimension_type_id","dmi_assessment_type_id");
	private final List<String> programHeader = List.of("program_name","program_description");
	private final List<String> customerTypeHeader = List.of("name","description");
	private final List<String> subprocessMetricHeader = List.of("subprocess_id","kpi_metric_id","unit_of_measure","baseline_value");
	private final List<String> subprocessMetricRealizationHeader = List.of("subprocess_metric_id","subprocess_id","kpi_metric_id","unit_of_measure","baseline_value","actual_value","audited_value","metric_date");
	private final List<String> subprocessHeader = List.of("process_id","name","customer_type_id","inter_division","description","financial_year_id","priority_id","delivery_unit_id","business_unit_id","crq_number","start_date","deployment_date","duration_in_days",
															"program_id","status_id","solution_type_id","key_finding_id","focus_area_id");
	private final List<String> statusHeader = List.of("name","description","phase_id");
	private final List<String> priorityHeader = List.of("priority_name","description");
	private final List<String> dimensionHeader = List.of("name","description","weight");
	private final List<String> subdimensionTypeHeader = List.of("name","description","weight");
	private final List<String> subdimensionHeader = List.of("name","description","dmm_dimension_id");
	private final List<String> assessmentTypeHeader = List.of("name","description");
	private final List<String> kpiMetricsHeader = List.of("metric_name","metric_description","kpi_category_id","kpi_metric_type_id","kpi_nature","kpi_trend");
	private final List<String> kpiCategoriesHeader = List.of("category_name","category_description");
	private final List<String> kpiMetricTypesHeader = List.of("type_name","type_description");
	private final List<String> deliveryUnitHeader = List.of("unit_name","team_lead","description");
	private final List<String> averageDmiHeader = List.of("subprocess_id","dmi_assessment_type_id","dmm_dimension_id","dmm_dimension_weight","subdimension_id","subdimension_type_id","assessment_scale");
	private final List<String> dmiLevelHeader = List.of("name","description","min_value","max_value");
	private final String processCsv = "process.csv";
	private final String businessUnitCsv = "business_unit.csv";

	private final Map<String,Parent> kpiMetricsParents = Map.of(
		"kpi_category_id",new Parent("kpi_categories",List.of("category_name")),
		"kpi_metric_type_id",new Parent("kpi_metric_types",List.of("type_name"))
	);

	private final Map<String,Parent> subdimensionParents = Map.of(
		"dmm_dimension_id",new Parent("dmm_dimension",List.of("name"))
	);

	private final Map<String,Parent> statusParents = Map.of(
		"phase_id",new Parent("phase",List.of("name"))
	);

	private final Map<String,Parent> subprocessParents = Map.of(
		"process_id",new Parent("process",List.of("name")),
		"priority_id",new Parent("priority",List.of("priority_name")),
		"customer_type_id",new Parent("customer_type",List.of("name")),
		"business_unit_id",new Parent("business_unit",List.of("unit_name")),
		"status_id",new Parent("status",List.of("name")),
		"solution_type_id",new Parent("solution_type",List.of("name")),
		"key_finding_id",new Parent("key_findings",List.of("name")),
		"focus_area_id",new Parent("focus_areas",List.of("area_name")),
		"program_id",new Parent("programs",List.of("program_name")),
		"delivery_unit_id",new Parent("delivery_unit_entity",List.of("unit_name"))
	);

	private final Map<String,Parent> subprocessSubdimensionParents = Map.of(
		"subprocess_id",new Parent("subprocess",List.of("name")),
		"subdimension_id",new Parent("dmi_subdimension",List.of("name")),
		"subdimension_type_id",new Parent("subdimension_type",List.of("name")),
		"dmi_assessment_type_id",new Parent("dmi_assessment_type",List.of("name"))
	);

	private final Map<String,Parent> subprocessMetricParents = Map.of(
		"subprocess_id",new Parent("subprocess",List.of("name")),
		"kpi_metric_id",new Parent("kpi_metrics",List.of("metric_name"))
	);

	private final Map<String,Parent> subprocessMetricRealizationParents = Map.of(
		"subprocess_metric_id",new Parent("subprocess_metrics",List.of("subprocess_id","kpi_metric_id")),
		"subprocess_id",new Parent("subprocess",List.of("name")),
		"kpi_metric_id",new Parent("kpi_metrics",List.of("metric_name"))
	);

	private final Map<String,Parent> averageDmiParents = Map.of(
		"subprocess_id",new Parent("subprocess",List.of("name")),
		"subdimension_id",new Parent("dmi_subdimension",List.of("name")),
		"subdimension_type_id",new Parent("subdimension_type",List.of("name")),
		"dmi_assessment_type_id",new Parent("dmi_assessment_type",List.of("name")),
		"dmm_dimension_id",new Parent("dmm_dimension",List.of("name"))
	);

	private final Map<String, CsvDetails> csvDetailsAll;

	{
		Map<String, CsvDetails> map = new HashMap<>();
		map.put("process", new CsvDetails(processHeader, processCsv, null));
		map.put("subprocess", new CsvDetails(subprocessHeader, null, subprocessParents));
		map.put("subprocess_metrics", new CsvDetails(subprocessMetricHeader, null, subprocessMetricParents));
		map.put("subprocess_metric_realizations", new CsvDetails(subprocessMetricRealizationHeader, null, subprocessMetricRealizationParents));
		map.put("business_unit", new CsvDetails(businessUnitHeader, businessUnitCsv, null));
		map.put("phase", new CsvDetails(phaseHeader, null, null));
		map.put("solution_type", new CsvDetails(solutionTypeHeader, null, null));
		map.put("focus_areas", new CsvDetails(focusAreaHeader, null, null));
		map.put("key_findings", new CsvDetails(keyFindingHeader, null, null));
		map.put("users", new CsvDetails(userHeader, null, null));
		map.put("subprocess_subdimension", new CsvDetails(subprocessSubdimensionHeader, null, subprocessSubdimensionParents));
		map.put("programs", new CsvDetails(programHeader, null, null));
		map.put("priority", new CsvDetails(priorityHeader, null, null));
		map.put("dmm_dimension", new CsvDetails(dimensionHeader, null, null));
		map.put("dmi_subdimension", new CsvDetails(subdimensionHeader, null, subdimensionParents));
		map.put("average_dmi_weighted_dmi", new CsvDetails(averageDmiHeader, null, averageDmiParents));
		map.put("status", new CsvDetails(statusHeader, null, statusParents));
		map.put("dmi_assessment_type", new CsvDetails(assessmentTypeHeader, null, null));
		map.put("subdimension_type", new CsvDetails(subdimensionTypeHeader, null, null));
		map.put("customer_type", new CsvDetails(customerTypeHeader, null, null));
		map.put("delivery_unit_entity", new CsvDetails(deliveryUnitHeader, null, null));
		map.put("kpi_metrics", new CsvDetails(kpiMetricsHeader, null, kpiMetricsParents));
		map.put("kpi_categories", new CsvDetails(kpiCategoriesHeader, null, null));
		map.put("kpi_metric_types", new CsvDetails(kpiMetricTypesHeader, null, null));
		map.put("dmi_level", new CsvDetails(dmiLevelHeader, null, null));
		
		csvDetailsAll = Collections.unmodifiableMap(map);
	}


	private final Set<String> csvDetailKeys = Set.of(
		"dmi_level"
		// Add more keys here as needed, e.g.:
		// "kpi_categories",
		// "kpi_metric_types"
	);

	private final Map<String, CsvDetails> csvDetails = csvDetailsAll;

	private final Map<String, CsvDetails> csvDetails1 = csvDetailsAll.entrySet()
		.stream()
		.filter(entry -> csvDetailKeys.contains(entry.getKey()))
		.collect(Collectors.toUnmodifiableMap(Map.Entry::getKey, Map.Entry::getValue));


	public static void main(String[] args) {
		SpringApplication.run(FormatterApplication.class, args);
	}

	@Bean
	CommandLineRunner run(){
		return args -> {

			List<String> tables = new ArrayList<>(csvDetails.keySet());

			//log.info(runGetAllChildTables(schema,"subprocess").toString());

			//generateExcelWithFilledForeignKeys();

			//runTruncateTableCascade(schema, "subprocess"); // subprocess

			runBulkLoadToPostgresWithTruncate(tables);
			

		};
	}

	public Set<String> runGetAllChildTables(String schema, String tableName){
		try (Connection conn = PostgresConnection.connect()) {
			return getAllChildTables(conn, tableName, schema);
		} catch (SQLException e) {
			log.error("❌ Failed to truncate table: {}", e.getMessage(), e);
			throw new RuntimeException("Truncate failed", e);
		}
	}

	private Set<String> getAllChildTables(Connection conn, String parentTable, String schema) throws SQLException {
		Set<String> visited = new HashSet<>();
		getChildTablesRecursive(conn, parentTable, schema, visited);
		return visited;
	}

	private void getChildTablesRecursive(Connection conn, String table, String schema, Set<String> visited) throws SQLException {
		String query = """
			SELECT DISTINCT tc.table_name AS child_table
			FROM information_schema.table_constraints AS tc
			JOIN information_schema.key_column_usage AS kcu
				ON tc.constraint_name = kcu.constraint_name
			JOIN information_schema.constraint_column_usage AS ccu
				ON ccu.constraint_name = tc.constraint_name
			WHERE tc.constraint_type = 'FOREIGN KEY'
			AND ccu.table_name = ?
			AND ccu.table_schema = ?
		""";

		try (PreparedStatement stmt = conn.prepareStatement(query)) {
			stmt.setString(1, table);
			stmt.setString(2, schema);

			try (ResultSet rs = stmt.executeQuery()) {
				while (rs.next()) {
					String child = rs.getString("child_table");
					if (!visited.contains(child)) {
						visited.add(child);
						// Recurse to find children of this child
						getChildTablesRecursive(conn, child, schema, visited);
					}
				}
			}
		}
	}


	public List<String> runGetChildTables(String schema, String tableName){
		try (Connection conn = PostgresConnection.connect()) {
			return getChildTables(conn, tableName, schema);
		} catch (SQLException e) {
			log.error("❌ Failed to truncate table: {}", e.getMessage(), e);
			throw new RuntimeException("Truncate failed", e);
		}
	}

	private List<String> getChildTables(Connection conn, String parentTable, String schema) throws SQLException {
		String query = """
			SELECT DISTINCT tc.table_name AS child_table
			FROM information_schema.table_constraints AS tc
			JOIN information_schema.key_column_usage AS kcu
			ON tc.constraint_name = kcu.constraint_name
			JOIN information_schema.constraint_column_usage AS ccu
			ON ccu.constraint_name = tc.constraint_name
			WHERE tc.constraint_type = 'FOREIGN KEY'
			AND ccu.table_name = ?
			AND ccu.table_schema = ?
		""";

		try (PreparedStatement stmt = conn.prepareStatement(query)) {
			stmt.setString(1, parentTable);
			stmt.setString(2, schema);

			List<String> children = new ArrayList<>();
			try (ResultSet rs = stmt.executeQuery()) {
				while (rs.next()) {
					children.add(rs.getString("child_table"));
				}
			}
			return children;
		}
	}

	public void runTruncateTableCascade(String schema, String tableName){
		try (Connection conn = PostgresConnection.connect()) {
			truncateTableCascade(conn, tableName, schema);
		} catch (SQLException e) {
			log.error("❌ Failed to truncate table {}: {}",tableName, e.getMessage(), e);
			throw new RuntimeException("Truncate failed", e);
		}
	}

	public void runTruncateTable(String schema, String tableName){
		try (Connection conn = PostgresConnection.connect()) {
			truncateTable(conn, tableName, schema);
		} catch (SQLException e) {
			log.error("❌ Failed to truncate table {}: {}", tableName, e.getMessage(), e);
			throw new RuntimeException("Truncate failed", e);
		}
	}

	private void truncateTableCascade(Connection conn, String table, String schema) throws SQLException {
		Set<String> childTables = getAllChildTables(conn, table, schema);
		String sql = "TRUNCATE TABLE " + schema + "." + table + " CASCADE";
		try (Statement stmt = conn.createStatement()) {
			stmt.executeUpdate(sql);
			if (!childTables.isEmpty()) {
				log.info("✅ Truncated table '{}' and its children: {}", table, String.join(", ", childTables));
			} else {
				log.info("✅ Truncated table '{}'", table);
			}
		}
	}

	private void truncateTable(Connection conn, String table, String schema) throws SQLException {
		String sql = "TRUNCATE TABLE " + schema + "." + table;
		try (Statement stmt = conn.createStatement()) {
			stmt.executeUpdate(sql);
			log.info("✅ Truncated table '{}'", table);
		}
	}

	public void runBulkLoadToPostgres(List<String> tables){
		verifyTablesAndColumns(tables);
		tables = getLoadOrder(tables);
		log.info("Order of loading the tables: {}",String.join(", ", tables));
		bulkLoadToPostgres(tables);
	}

	public void runBulkLoadToPostgresWithTruncate(List<String> tables){
		verifyTablesAndColumns(tables);
		tables = getLoadOrder(tables);
		log.info("Order of loading the tables: {}",String.join(", ", tables));
		bulkLoadToPostgresWithTruncate(tables);
	}

	private void bulkLoadToPostgresWithTruncate(List<String> tables) {
		List<String> loadedTables = new ArrayList<>();
		Connection connection = null;  

		try {
			connection = PostgresConnection.connect();  

			try (Workbook workbook = new XSSFWorkbook(generatedExcelFilepath)) {

				for (String table : tables) {
					String sheetName = table;
					Sheet sheet = workbook.getSheet(sheetName);
					if (sheet == null){
						log.info("Skipping sheet {} since it has not been found.",sheetName);
						continue;
					}

					File csv = convertSheetToCsv(sheet);
					bulkLoad(connection, sheet, csv);

					loadedTables.add(table);
					csv.deleteOnExit();
				}

			}
		} catch (SQLException | IOException e) {
			log.error("Fatal error during bulk loading: {}", e.getMessage(), e);

			if (connection != null && !loadedTables.isEmpty()) {
				Collections.reverse(loadedTables);
				log.info("The following tables will be truncated: {}", String.join(", ", loadedTables));
				List<String> failedTruncates = new ArrayList<>();
				for (String table : loadedTables) {
					try {
						truncateTableCascade(connection, table, schema);
					} catch (SQLException e1) {
						log.error("An error occured while truncating table {}",table, e1);
						failedTruncates.add(table);
					}
				}
				if (!failedTruncates.isEmpty()) {
					log.warn("Some tables failed to truncate: {}", failedTruncates);
				}
			}

			throw new RuntimeException("Database or file connection failed", e);
		} finally {
			if (connection != null) {
				try {
					connection.close();
				} catch (SQLException ex) {
					log.warn("Failed to close connection", ex);
				}
			}
		}

		// Rest of your file move code...
		log.info("✅ Bulk loading the sheets was successful.");

		Path source = Paths.get(generatedExcelFilepath);
		Path targetDir = Paths.get(processedExcelDirectory);
		Path target = targetDir.resolve(source.getFileName());

		try {
			Files.move(source, target, StandardCopyOption.REPLACE_EXISTING);
			log.info("Excel file moved to {}", target);
		} catch (IOException e) {
			log.info("Error while moving excel file to {}", target);
		}
	}




	private void bulkLoadToPostgres(List<String> tables) {

		try (Connection connection = PostgresConnection.connect();
			Workbook workbook = new XSSFWorkbook(generatedExcelFilepath)) {

			for (String table : tables) {
				String sheetName = table;
				Sheet sheet = workbook.getSheet(sheetName);
				if (sheet == null){
					log.info("Skipping sheet {} since it has not been found.",sheetName);
					continue;
				}

				File csv = convertSheetToCsv(sheet);
				bulkLoad(connection, sheet, csv);

				// Optionally delete temp CSV
				csv.deleteOnExit();
				
			}

		} catch (SQLException | IOException e) {
			log.error("Fatal error during bulk loading: {}", e.getMessage(), e);
			throw new RuntimeException("Database or file connection failed", e);
		}

		log.info("✅ Bulk loading the sheets was successful.");

		Path source = Paths.get(generatedExcelFilepath);
		Path targetDir = Paths.get(processedExcelDirectory);
		Path target = targetDir.resolve(source.getFileName());

		try {
			Files.move(source, target, StandardCopyOption.REPLACE_EXISTING);
			log.info("Excel file moved to {}", target);
		} catch (IOException e) {
			log.info("Error while moving excel file to {}",target);
		}
        
	}

	private void bulkLoad(Connection conn, Sheet sheet, File csvFile) throws SQLException {
		String tableName = sheet.getSheetName();
		List<String> columnNames = extractHeaders(sheet);
		String columns = String.join(", ", columnNames);
		String copySql = "COPY " + schema + "." + tableName + " (" + columns + ") FROM STDIN WITH (FORMAT CSV, HEADER true)";
		log.info("Loading data in table {}",tableName);
		log.info("Bulk Insert Statement: {}",copySql);
		 
		PGConnection pgConn = conn.unwrap(org.postgresql.PGConnection.class);
		try (FileReader reader = new FileReader(csvFile)) {
			pgConn.getCopyAPI().copyIn(copySql, reader);
			log.info("Sheet {} has been loaded successfully.",tableName);
		} catch (IOException e) {
			throw new SQLException("Failed to read CSV file: " + e.getMessage(), e);
		}
	}


	private File convertSheetToCsv(Sheet sheet) throws IOException {
		File tempCsv = File.createTempFile(sheet.getSheetName(), ".csv");
		try (BufferedWriter writer = new BufferedWriter(new FileWriter(tempCsv))) {
			int maxColumns = extractHeaders(sheet).size();
			for (Row row : sheet) {
				List<String> values = new ArrayList<>();
				for (int i = 0; i < maxColumns; i++) {
					Cell cell = row.getCell(i, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK);
					String cellValue = escapeForCsv(getCellValueAsString(cell));
					//log.info("Value written: {}",cellValue);
					values.add(cellValue);
				}
				writer.write(String.join(",", values));
				writer.newLine();
			}
		}
		return tempCsv;
	}

	private String escapeForCsv(String value) {
		if (value == null) return "";

		// Escape quotes by doubling them
		String escaped = value.replace("\"", "\"\"");

		// Wrap in quotes if it contains comma, quote, or newline
		if (escaped.contains(",") || escaped.contains("\"") || escaped.contains("\n")) {
			escaped = "\"" + escaped + "\"";
		}

		return escaped;
	}


	private static String getCellValueAsString(Cell cell) {
        switch (cell.getCellType()) {
            case STRING:
                return cell.getStringCellValue();
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    return cell.getDateCellValue().toString();
                } else {
                    return String.valueOf(cell.getNumericCellValue());
                }
            case BOOLEAN:
                return String.valueOf(cell.getBooleanCellValue());
            case BLANK:
                return "";
            default:
                return "";
        }
    }

	private List<String> getLoadOrder(List<String> tablesToLoad){
		try (Connection conn = PostgresConnection.connect()) {

            Map<String, Set<String>> graph = getTableDependencies(conn, schema);
            List<String> loadOrder = getSortedLoadOrder(graph);
			Collections.reverse(loadOrder);
			log.info("Tables found: {}",loadOrder);
			final List<String> loadOrderSubset = (tablesToLoad != null)
				? getLoadOrderSubset(loadOrder, tablesToLoad)
				: loadOrder;

			if (tablesToLoad != null && loadOrderSubset.size() != tablesToLoad.size()) {
				List<String> allTables = new ArrayList<>(loadOrderSubset);
				List<String> notFoundTables = tablesToLoad.stream().filter(t -> !loadOrderSubset.contains(t)).toList();
				log.warn("Some tables were not found in the dependency graph: {}",notFoundTables);
				allTables.addAll(notFoundTables);
				return allTables;
			}
			return loadOrderSubset;

        } catch (SQLException e) {
            log.error("Fatal error during checking loading order: {}", e.getMessage(), e);
			throw new RuntimeException("Database connection failed", e);
        }
	}

	List<String> getLoadOrderSubset(List<String> allTablesInOrder, List<String> tablesToLoad) {
		Set<String> targetSet = new HashSet<>(tablesToLoad);
		List<String> result = new ArrayList<>();

		for (String table : allTablesInOrder) {
			if (targetSet.contains(table)) {
				result.add(table);
			}
			if(tablesToLoad.size() == result.size())
				break;
		}

		return result;
	}

	public Map<String, Set<String>> getTableDependencies(Connection connection, String schema) throws SQLException {
        Map<String, Set<String>> dependencyGraph = new HashMap<>();

        String sql = """
            SELECT
                tc.table_name AS child_table,
                ccu.table_name AS parent_table
            FROM
                information_schema.table_constraints AS tc
                JOIN information_schema.key_column_usage AS kcu
                  ON tc.constraint_name = kcu.constraint_name
                 AND tc.table_schema = kcu.table_schema
                JOIN information_schema.constraint_column_usage AS ccu
                  ON ccu.constraint_name = tc.constraint_name
                 AND ccu.table_schema = tc.table_schema
            WHERE tc.constraint_type = 'FOREIGN KEY'
              AND tc.table_schema = ?
        """;

        try (PreparedStatement stmt = connection.prepareStatement(sql)) {
            stmt.setString(1, schema);
            try (ResultSet rs = stmt.executeQuery()) {
                while (rs.next()) {
                    String child = rs.getString("child_table");
                    String parent = rs.getString("parent_table");

                    dependencyGraph.computeIfAbsent(child, k -> new HashSet<>()).add(parent);
                    dependencyGraph.putIfAbsent(parent, new HashSet<>()); // Ensure all nodes are present
                }
            }
        }

        return dependencyGraph;
    }

	public List<String> getSortedLoadOrder(Map<String, Set<String>> graph) {
        List<String> sorted = new ArrayList<>();
        Set<String> visited = new HashSet<>();
        Set<String> visiting = new HashSet<>();

        for (String node : graph.keySet()) {
            if (!visited.contains(node)) {
                if (!topoSort(node, graph, visited, visiting, sorted)) {
                    throw new IllegalStateException("Cycle detected in table dependencies!");
                }
            }
        }

        Collections.reverse(sorted); // Topological sort
        return sorted;
    }

    private boolean topoSort(String node, Map<String, Set<String>> graph, Set<String> visited,
                             Set<String> visiting, List<String> sorted) {
        if (visiting.contains(node)) return false; // cycle

        if (visited.contains(node)) return true;

        visiting.add(node);
        for (String neighbor : graph.getOrDefault(node, Collections.emptySet())) {
            if (!topoSort(neighbor, graph, visited, visiting, sorted)) return false;
        }
        visiting.remove(node);
        visited.add(node);
        sorted.add(node);
        return true;
    }


	private void verifyTablesAndColumns(List<String> tables) {
		List<String> validationErrors = new ArrayList<>();
		List<String> sheetValidationErrors = new ArrayList<>();

		try (Connection connection = PostgresConnection.connect();
			Workbook inputWorkbook = new XSSFWorkbook(generatedExcelFilepath)) {

			for (String table : tables) {
				String sheetName = table;
				try {
					String tableName = sheetName;
					Sheet sheet = inputWorkbook.getSheet(sheetName);

					if (sheet == null) {
						sheetValidationErrors.add("❌ Sheet not found in Excel: " + sheetName);
						continue;
					}

					List<String> columnNames = extractHeaders(sheet);

					if (!tableExists(connection, schema, tableName)) {
						validationErrors.add("❌ Table not found in DB: " + tableName);
						continue;
					}

					Set<String> dbColumns = getDbColumns(connection, schema, tableName);
					for (String column : columnNames) {
						if (!dbColumns.contains(column)) {
							validationErrors.add("❌ Missing column in table '" + tableName + "': " + column);
						}
					}
				} catch (Exception e) {
					String errorMsg = String.format("❌ Error processing sheet '%s': %s", sheetName, e.getMessage());
					log.error(errorMsg, e);
					validationErrors.add(errorMsg);
				}
			}

		} catch (SQLException | IOException e) {
			log.error("Fatal error during validation: {}", e.getMessage(), e);
			throw new RuntimeException("Database or file connection failed", e);
		}

		if(!sheetValidationErrors.isEmpty()){
			log.warn("{} sheets were not found.",sheetValidationErrors.size());
		}

		if (!validationErrors.isEmpty()) {
			validationErrors.forEach(error -> log.error(error));
			throw new RuntimeException("Validation failed with " + validationErrors.size() + " error(s).");
		}

		log.info("✅ Validation passed: all tables and columns exist.");
	}


	boolean tableExists(Connection conn, String schema, String tableName) throws SQLException {
		ResultSet rs = conn.getMetaData().getTables(null, schema, tableName, new String[] {"TABLE"});
		return rs.next();
	}

	Set<String> getDbColumns(Connection conn, String schema,String tableName) throws SQLException {
		Set<String> columns = new HashSet<>();
		ResultSet rs = conn.getMetaData().getColumns(null, schema, tableName, null);
		while (rs.next()) {
			columns.add(rs.getString("COLUMN_NAME"));
		}
		return columns;
	}

	List<String> extractHeaders(Sheet sheet) {
		Row headerRow = sheet.getRow(0);
		List<String> headers = new ArrayList<>();
		for (Cell cell : headerRow) {
			headers.add(cell.getStringCellValue().trim());
		}
		return headers;
	}

	public void generateExcel(){
		CommonCsvDetails commonCsvDetails = new CommonCsvDetails();
		ConnectionDetails connectionDetails = new ConnectionDetails();
		GenerateExcel generateExcel = new GenerateExcel(csvDetails,commonCsvDetails,connectionDetails);
		generateExcel.generateExcel();
	}

	public void generateExcelWithFilledForeignKeys(){
		CommonCsvDetails commonCsvDetails = new CommonCsvDetails();
		ConnectionDetails connectionDetails = new ConnectionDetails();
		GenerateExcel generateExcel = new GenerateExcel(csvDetails,commonCsvDetails,connectionDetails);
		generateExcel.generateExcelWithFilledForeignKeysV2();
	}
	

	public class PostgresConnection {
		public static Connection connect() throws SQLException {
			String url = "jdbc:postgresql://10.197.30.73:5475/itautodb";
			String user = "test";
			String password = "test";

			return DriverManager.getConnection(url, user, password);
		}
	}

	@Data
	@NoArgsConstructor
	@AllArgsConstructor
	public class ConnectionDetails {
		private String dbSchema = schema;
	}

	@Data
	@NoArgsConstructor
	@AllArgsConstructor
	public class CsvDetails {
		private List<String> headers;
		private String filepath;
		private Map<String,Parent> parentDetails;
	}

	@Data
	@NoArgsConstructor
	@AllArgsConstructor
	public class Parent{
		private String name;
		private List<String> columns;
	}

	@Data
	@NoArgsConstructor
	@AllArgsConstructor
	public class CommonCsvDetails{
		private String commonCsvPath = csvPath;
		private  List<String> commonHeaders = commonHeader;
		private String originalExcelFilepath = excelFilePath;
		private String commonExcelPath = excelPath;
	}
}
