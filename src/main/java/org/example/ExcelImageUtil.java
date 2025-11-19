package org.example;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.util.IOUtils;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.InputStream;

public class ExcelImageUtil {

    /**
     * Embeds an image (e.g., PNG screenshot) into an existing Excel file at a specific cell position.
     *
     * @param excelPath path to the .xlsx file
     * @param sheetName sheet name (created if missing)
     * @param imagePath path to the image file (PNG/JPG)
     * @param col column index (0-based)
     * @param row row index (0-based)
     * @param scale optional scale (1.0 = original size)
     */
    public static void insertImage(String excelPath, String sheetName, String imagePath, int col, int row, double scale) {
        try (FileInputStream fis = new FileInputStream(excelPath);
             Workbook workbook = WorkbookFactory.create(fis)) {

            Sheet sheet = workbook.getSheet(sheetName);
            if (sheet == null) {
                sheet = workbook.createSheet(sheetName);
            }

            InputStream is = new FileInputStream(imagePath);
            byte[] bytes = IOUtils.toByteArray(is);
            is.close();

            int pictureIdx = workbook.addPicture(bytes, Workbook.PICTURE_TYPE_PNG);

            Drawing<?> drawing = sheet.createDrawingPatriarch();

            // anchor image top-left corner to a cell
            CreationHelper helper = workbook.getCreationHelper();
            ClientAnchor anchor = helper.createClientAnchor();
            anchor.setCol1(col);
            anchor.setRow1(row);

            Picture pict = drawing.createPicture(anchor, pictureIdx);
            pict.resize(scale); // adjust size relative to cell

            // write back
            try (FileOutputStream fos = new FileOutputStream(excelPath)) {
                workbook.write(fos);
            }

            workbook.close();
        } catch (Exception e) {
            e.printStackTrace();
        }
    }
}
