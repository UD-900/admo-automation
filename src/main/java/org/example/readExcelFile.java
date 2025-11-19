package org.example;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;

public class readExcelFile {
    public Sheet readExcel(String filePath, String fileName, String sheetName) throws IOException {
        File file = new File(filePath + "\\" + fileName);
        FileInputStream fileInputStream = new FileInputStream(file);
        Workbook wb = null;
        String fileExtensionCheck = fileName.substring(fileName.indexOf("."));
        if (fileExtensionCheck.equalsIgnoreCase(".xlsx")){
            wb = new XSSFWorkbook(fileInputStream);
        } else {
            wb = new HSSFWorkbook(fileInputStream);
        }
        Sheet sheet = wb.getSheet(sheetName);
        return sheet;
    }
}
