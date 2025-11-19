package org.example;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.List;

public class ExcelWriterUtil {

    /**
     * Append a row (list of string values) to the given sheet in the workbook.
     * If the sheet doesn't exist, it will be created.
     *
     * @param filePath  path to the .xlsx file
     * @param sheetName sheet to append to
     * @param rowData   list of cell values for the new row
     * @throws IOException on file/IO errors
     */
    public static void appendRow(String filePath, String sheetName, List<String> rowData) throws IOException {
        File file = new File(filePath);

        // If file doesn't exist, create a new workbook and sheet
        Workbook workbook;
        if (!file.exists()) {
            workbook = new XSSFWorkbook();
        } else {
            FileInputStream fis = new FileInputStream(file);
            workbook = WorkbookFactory.create(fis);
            fis.close();
        }

        Sheet sheet = workbook.getSheet(sheetName);
        if (sheet == null) {
            sheet = workbook.createSheet(sheetName);
        }

        int newRowNum = sheet.getLastRowNum();
        // If sheet is empty, getLastRowNum() returns 0 but row 0 may be empty.
        // Safer approach: find first empty row
        int rowIndex = sheet.getPhysicalNumberOfRows() == 0 ? 0 : sheet.getLastRowNum() + 1;

        Row row = sheet.createRow(rowIndex);

        for (int i = 0; i < rowData.size(); i++) {
            Cell cell = row.createCell(i, CellType.STRING);
            cell.setCellValue(rowData.get(i) == null ? "" : rowData.get(i));
        }

        // write back to file
        try (FileOutputStream fos = new FileOutputStream(filePath)) {
            workbook.write(fos);
        } finally {
            workbook.close();
        }
    }

    /**
     * Write or update a single cell in an existing workbook. If sheet/row/cell don't exist, they'll be created.
     *
     * @param filePath  path to the .xlsx file
     * @param sheetName sheet name
     * @param rowIndex  zero-based row index
     * @param colIndex  zero-based column index
     * @param value     string value to write
     * @throws IOException on file/IO errors
     */
    public static void writeCell(String filePath, String sheetName, int rowIndex, int colIndex, String value) throws IOException {
        File file = new File(filePath);

        Workbook workbook;
        if (!file.exists()) {
            workbook = new XSSFWorkbook();
        } else {
            FileInputStream fis = new FileInputStream(file);
            workbook = WorkbookFactory.create(fis);
            fis.close();
        }

        Sheet sheet = workbook.getSheet(sheetName);
        if (sheet == null) {
            sheet = workbook.createSheet(sheetName);
        }

        Row row = sheet.getRow(rowIndex);
        if (row == null) {
            row = sheet.createRow(rowIndex);
        }

        Cell cell = row.getCell(colIndex);
        if (cell == null) {
            cell = row.createCell(colIndex, CellType.STRING);
        } else {
            cell.setCellType(CellType.STRING);
        }

        cell.setCellValue(value == null ? "" : value);

        // write back
        try (FileOutputStream fos = new FileOutputStream(filePath)) {
            workbook.write(fos);
        } finally {
            workbook.close();
        }
    }
}
