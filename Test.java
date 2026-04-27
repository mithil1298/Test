import com.fasterxml.jackson.databind.JsonNode;
import com.fasterxml.jackson.databind.ObjectMapper;
import com.fasterxml.jackson.databind.node.ObjectNode;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.*;
import java.nio.file.*;
import java.util.*;

/**
 * Reads a country code mapping Excel file (col A = 3-digit code, col B = 2-letter code)
 * and an input JSON template. For each row, replaces the country code field in the JSON
 * with the 3-digit code and writes the output file with the 2-letter code as suffix.
 *
 * Dependencies (Maven):
 *   - com.fasterxml.jackson.core:jackson-databind:2.15.2
 *   - org.apache.poi:poi-ooxml:5.2.3
 *
 * Usage:
 *   java CountryJsonGenerator <excel_file> <input_json_file> <output_dir> <country_code_json_field>
 *
 * Example:
 *   java CountryJsonGenerator countries.xlsx input.json output/ countryCode
 */
public class CountryJsonGenerator {

    public static void main(String[] args) throws Exception {
        if (args.length < 4) {
            System.err.println("Usage: CountryJsonGenerator <excel_file> <input_json_file> <output_dir> <country_code_json_field>");
            System.err.println("Example: CountryJsonGenerator countries.xlsx input.json ./output countryCode");
            System.exit(1);
        }

        String excelPath        = args[0];
        String inputJsonPath    = args[1];
        String outputDir        = args[2];
        String countryCodeField = args[3];

        // --- 1. Read country code mappings from Excel ---
        List<CountryCode> countryCodes = readExcel(excelPath);
        System.out.printf("Loaded %d country code mappings from Excel.%n", countryCodes.size());

        // --- 2. Read input JSON template ---
        ObjectMapper mapper = new ObjectMapper();
        String rawJson = Files.readString(Path.of(inputJsonPath));
        JsonNode templateJson = mapper.readTree(rawJson);

        // --- 3. Validate the country code field exists in the JSON ---
        JsonNode fieldNode = findField(templateJson, countryCodeField);
        if (fieldNode == null) {
            throw new IllegalArgumentException(
                "Field '" + countryCodeField + "' not found in the input JSON. Check the field name.");
        }

        // --- 4. Create output directory if it doesn't exist ---
        Path outDir = Path.of(outputDir);
        Files.createDirectories(outDir);

        // --- 5. Derive base file name (without extension) ---
        String inputFileName = Path.of(inputJsonPath).getFileName().toString();
        String baseName = inputFileName.endsWith(".json")
                ? inputFileName.substring(0, inputFileName.length() - 5)
                : inputFileName;

        // --- 6. Generate one JSON file per country ---
        int successCount = 0;
        for (CountryCode cc : countryCodes) {
            try {
                // Deep-copy the template so each iteration is independent
                JsonNode copy = templateJson.deepCopy();

                // Replace the country code field value with the 3-digit code
                setField(copy, countryCodeField, cc.threeDigit);

                // Write to: <outputDir>/<baseName>_<2-letter>.json
                String outputFileName = baseName + "_" + cc.twoLetter + ".json";
                Path outputPath = outDir.resolve(outputFileName);

                mapper.writerWithDefaultPrettyPrinter()
                      .writeValue(outputPath.toFile(), copy);

                successCount++;
            } catch (Exception e) {
                System.err.printf("ERROR generating file for country [%s/%s]: %s%n",
                        cc.threeDigit, cc.twoLetter, e.getMessage());
            }
        }

        System.out.printf("Done. Generated %d/%d JSON files in: %s%n",
                successCount, countryCodes.size(), outDir.toAbsolutePath());
    }

    // ---------------------------------------------------------------------------
    // Excel reading
    // ---------------------------------------------------------------------------

    /**
     * Reads the Excel file. Expects:
     *   Column A (index 0): 3-digit country code  (e.g. "276")
     *   Column B (index 1): 2-letter country code (e.g. "DE")
     * Skips the header row if the first cell is non-numeric / looks like a header.
     */
    private static List<CountryCode> readExcel(String excelPath) throws IOException {
        List<CountryCode> list = new ArrayList<>();

        try (FileInputStream fis = new FileInputStream(excelPath);
             Workbook workbook = new XSSFWorkbook(fis)) {

            Sheet sheet = workbook.getSheetAt(0);
            DataFormatter formatter = new DataFormatter();

            for (Row row : sheet) {
                if (row == null) continue;

                Cell colA = row.getCell(0);
                Cell colB = row.getCell(1);

                if (colA == null || colB == null) continue;

                String threeDigit = formatter.formatCellValue(colA).trim();
                String twoLetter  = formatter.formatCellValue(colB).trim();

                // Skip header row or empty rows
                if (threeDigit.isEmpty() || twoLetter.isEmpty()) continue;
                if (!threeDigit.matches("\\d{3}")) continue; // must be numeric 3-digit

                list.add(new CountryCode(threeDigit, twoLetter.toUpperCase()));
            }
        }
        return list;
    }

    // ---------------------------------------------------------------------------
    // JSON field traversal — supports nested fields (e.g. "address.countryCode")
    // ---------------------------------------------------------------------------

    /**
     * Finds a field in a JSON tree by name. Supports dot-notation for nested paths.
     * Example: "address.country.code" will traverse address -> country -> code.
     */
    private static JsonNode findField(JsonNode root, String fieldPath) {
        String[] parts = fieldPath.split("\\.");
        JsonNode current = root;
        for (String part : parts) {
            if (current == null || !current.has(part)) return null;
            current = current.get(part);
        }
        return current;
    }

    /**
     * Sets a field value in a JSON tree by name. Supports dot-notation for nested paths.
     */
    private static void setField(JsonNode root, String fieldPath, String value) {
        String[] parts = fieldPath.split("\\.");
        JsonNode current = root;

        // Navigate to the parent of the target field
        for (int i = 0; i < parts.length - 1; i++) {
            current = current.get(parts[i]);
            if (current == null) {
                throw new IllegalStateException("Intermediate field '" + parts[i] + "' not found in JSON.");
            }
        }

        String leafField = parts[parts.length - 1];
        if (!(current instanceof ObjectNode)) {
            throw new IllegalStateException("Parent of '" + leafField + "' is not a JSON object node.");
        }
        ((ObjectNode) current).put(leafField, value);
    }

    // ---------------------------------------------------------------------------
    // Model
    // ---------------------------------------------------------------------------

    private static class CountryCode {
        final String threeDigit; // e.g. "276"
        final String twoLetter;  // e.g. "DE"

        CountryCode(String threeDigit, String twoLetter) {
            this.threeDigit = threeDigit;
            this.twoLetter  = twoLetter;
        }
    }
}
