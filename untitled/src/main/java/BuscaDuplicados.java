import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileInputStream;
import java.io.IOException;
import java.util.*;

public class BuscaDuplicados {

    public static void main(String[] args) {
        //Verificar ruta del archivo antes de ejecutar
        String filePath = "C:/Users/Pablo/Desktop/Pablo/Personal/Prueba angular/prueba Java/duplicados.xlsx";

        try {
            revisaDuplicadosPorColumna(filePath);
        } catch (IOException e) {
            System.out.println("Error al leer el archivo. Verificar la ruta o que el archivo no esté dañado: " + e.getMessage());
        }
    }

    public static void revisaDuplicadosPorColumna(String filePath) throws IOException {
        FileInputStream fis = new FileInputStream(filePath);
        Workbook workbook = new XSSFWorkbook(fis);
        Sheet sheet = workbook.getSheetAt(0); // Inica desde la primer hoja.

        Map<Integer, Map<String, List<Integer>>> columnData = new HashMap<>();

        for (Row row : sheet) {
            int rowNum = row.getRowNum() + 1;
            for (Cell cell : row) {
                int colIndex = cell.getColumnIndex();

                if (colIndex == 0) continue;

                String value = getCadena(cell).trim();

                if (value.isEmpty() || value.length() == 1) continue;

                columnData.putIfAbsent(colIndex, new HashMap<>());
                Map<String, List<Integer>> valueRows = columnData.get(colIndex);

                valueRows.putIfAbsent(value, new ArrayList<>());
                valueRows.get(value).add(rowNum);
            }
        }

        for (Map.Entry<Integer, Map<String, List<Integer>>> colEntry : columnData.entrySet()) {
            int colIndex = colEntry.getKey();
            Map<String, List<Integer>> valueRows = colEntry.getValue();

            System.out.println("Columna " + (colIndex + 1) + ":");
            boolean hasDuplicates = false;

            for (Map.Entry<String, List<Integer>> valEntry : valueRows.entrySet()) {
                List<Integer> rows = valEntry.getValue();
                int count = rows.size();
                String value = valEntry.getKey();

                String coincidence = null;
                if (count == 2) {
                    coincidence = "Baja";
                } else if (count == 3) {
                    coincidence = "Media";
                } else if (count >= 4) {
                    coincidence = "Alta";
                }

                if (coincidence != null) {
                    System.out.println(" El valor '" + value + "' tiene coincidencia: " + coincidence +
                            " | Filas: " + rows);
                    hasDuplicates = true;
                }
            }

            if (!hasDuplicates) {
                System.out.println("  No se encontraron duplicados.");
            }
        }

        workbook.close();
        fis.close();
    }

    private static String getCadena(Cell cell) {
        switch (cell.getCellType()) {
            case STRING:
                return cell.getStringCellValue().trim();
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    return cell.getDateCellValue().toString();
                } else {
                    double d = cell.getNumericCellValue();
                    if (d == (long) d) return String.valueOf((long) d);
                    else return String.valueOf(d);
                }
            case BOOLEAN:
                return String.valueOf(cell.getBooleanCellValue());
            case FORMULA:
                return cell.getCellFormula();
            case BLANK:
            default:
                return "";
        }
    }
}
