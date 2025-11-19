package org.example;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.util.IOUtils;

import java.io.*;
import java.text.SimpleDateFormat;
import java.util.Date;

public class ExcelReportManager {

    private final String excelPath;
    private final Workbook workbook;
    private final Sheet sheet;

    public ExcelReportManager(String excelPath, String sheetName) throws IOException {
        this.excelPath = excelPath;
        File file = new File(excelPath);

        if (file.exists()) {
            try (FileInputStream fis = new FileInputStream(file)) {
                this.workbook = WorkbookFactory.create(fis);
            }
        } else {
            this.workbook = WorkbookFactory.create(true); // create new XSSFWorkbook
        }

        Sheet existing = workbook.getSheet(sheetName);
        this.sheet = existing != null ? existing : workbook.createSheet(sheetName);

        // optional formatting
        sheet.setDefaultColumnWidth(20);
    }

    public void recordResult(String testName, String status, String screenshotPath) {
        try {
            int rowIndex = sheet.getLastRowNum() == 0 && sheet.getPhysicalNumberOfRows() == 0
                    ? 0 : sheet.getLastRowNum() + 1;
            Row row = sheet.createRow(rowIndex);

            // timestamp
            String time = new SimpleDateFormat("yyyy-MM-dd HH:mm:ss").format(new Date());

            row.createCell(0).setCellValue(testName);
            row.createCell(1).setCellValue(status);
            row.createCell(2).setCellValue(time);

            if (screenshotPath != null && new File(screenshotPath).exists()) {
                insertImage(rowIndex, 3, screenshotPath, 0.6);
            }
        } catch (Exception e) {
            e.printStackTrace();
        }
    }

    private void insertImage(int row, int col, String imagePath, double scale) throws IOException {
        InputStream is = new FileInputStream(imagePath);
        byte[] bytes = IOUtils.toByteArray(is);
        is.close();

        int pictureIdx = workbook.addPicture(bytes, Workbook.PICTURE_TYPE_PNG);
        Drawing<?> drawing = sheet.createDrawingPatriarch();

        CreationHelper helper = workbook.getCreationHelper();
        ClientAnchor anchor = helper.createClientAnchor();
        anchor.setCol1(col);
        anchor.setRow1(row);

        Picture pict = drawing.createPicture(anchor, pictureIdx);
        pict.resize(scale);
    }

    public void saveAndClose() {
        try (FileOutputStream fos = new FileOutputStream(excelPath)) {
            workbook.write(fos);
            workbook.close();
        } catch (IOException e) {
            e.printStackTrace();
        }
    }
}
