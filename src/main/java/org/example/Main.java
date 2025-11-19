package org.example;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import java.io.IOException;
import java.time.Duration;
import java.util.ArrayList;
import java.util.List;

public class Main {
    public static void main(String[] args) throws InterruptedException, IOException {
        /*
        @author : ardhinurkiswanto@gmail.com
        SDK version : corretto-24 (Amazon Corretto version)
        selenium version 4.38.0
        chromedriver verion 1.42
         */
        String projectRoot = System.getProperty("user.dir");
        String chromedriverPath = projectRoot + "/chromedriver.exe";
        String dbName = "database.xlsx";
        String sheetName = "data driven testing";
        WebDriver driver = lib.openChrome(chromedriverPath);

        readExcelFile bacaExcel = new readExcelFile();
        Sheet sheetDataInfo = bacaExcel.readExcel( projectRoot, dbName, "data_info");

        Row row = sheetDataInfo.getRow(1);
        Short lastCell = row.getLastCellNum();
        ArrayList<String> arrayList_dataInfo = new ArrayList<>();
        for (int idata_info = 0; idata_info < lastCell; idata_info++) {
            Cell cell = row.getCell(idata_info, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
            arrayList_dataInfo.add(String.valueOf(cell));
        }
        String URL = arrayList_dataInfo.get(0);
        String startData = arrayList_dataInfo.get(1).replace(".0", "");
        String endData = arrayList_dataInfo.get(2).replace(".0", "");

        if (startData.equalsIgnoreCase("null")) {
            startData = "1";
        }

        if (endData.equalsIgnoreCase("null")) {
            endData = "1";
        }

        driver.get(URL);

        driver.manage().timeouts().implicitlyWait(Duration.ofSeconds(5));

        ExcelReportManager report = new ExcelReportManager(projectRoot + "/" + dbName, "Evidence");

        for (int awal = Integer.parseInt(startData); awal < Integer.parseInt(endData) + 1; awal++){

            ArrayList<String> getListData   = lib.getDataSheet(projectRoot, dbName, "data driven testing", awal);

            String SCENARIO;
            SCENARIO                         = getListData.get(1);

            switch (SCENARIO){
                case "LOGIN" :

                    break;
                case "CHECKOUT" :

                    break;
            }

            if (lib.statusExecution.equalsIgnoreCase("PASSED")){
                ExcelWriterUtil.writeCell(projectRoot + "/" + dbName, sheetName, awal, 8, lib.statusExecution);
                ExcelWriterUtil.writeCell(projectRoot + "/" + dbName, sheetName, awal, 9, lib.remarks);
            } else if (lib.statusExecution.equalsIgnoreCase("FAILED")) {
                ExcelWriterUtil.writeCell(projectRoot + "/" + dbName, sheetName, awal, 8, lib.statusExecution);
                ExcelWriterUtil.writeCell(projectRoot + "/" + dbName, sheetName, awal, 9, lib.remarks);
            }

        }

        Thread.sleep(500);

        driver.quit();
    }

    public static void login(WebDriver driver, String username, String password){
        boolean visibilityLoginPage = false;
        boolean visibilityUsername;
        while (!visibilityLoginPage){
            try {
                //check if already in login page or login screen
                visibilityUsername = driver.findElements(By.tagName("input")).get(0).isDisplayed();
                if (visibilityUsername){
                    lib.sendKeysByAttribute(driver, "input", "placeholder", "Username", username);
                    lib.sendKeysByAttribute(driver, "input", "placeholder", "Password", password);
                    lib.clickByAttribute(driver, "input", "name", "login-button");
                    visibilityUsername = false;
                    visibilityLoginPage = true;
                    lib.statusExecution = "PASSED";
                    lib.remarks = "-";
                }
            } catch (Exception e){
                System.out.println("gagal login, masuk ke catch login");
                lib.statusExecution = "FAILED";
                lib.remarks = "gagal login";
            }
        }
    }

    public static boolean pageValidation(WebDriver driver, String tagName, String attribute, String kondisi, Integer attemp){
        boolean currentPage = false;
        String getAttribute = "";
        Integer tryingAttempt = 0;
        while (!currentPage){
            try {
                tryingAttempt ++;
                List<WebElement> webElementList = driver.findElements(By.tagName(tagName));
                for (int i = 0; i < ((List<?>) webElementList).size(); i++) {
                    try {
                        getAttribute = webElementList.get(i).getAttribute(attribute);
                        if (getAttribute.equalsIgnoreCase(kondisi)) {
                            currentPage = true;
                        }
                    } catch (Exception e) {
                        System.out.println("masuk ke catch pageValidation");
                    }
                }
            } catch (Exception e){
                System.out.println("masuk ke catch pageValidation up");
            }

            if (tryingAttempt == attemp){
                break;
            }
        }

        return currentPage;
    }
}