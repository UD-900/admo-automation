package org.example;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.chrome.ChromeOptions;

import java.io.IOException;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

public class lib {

    public static String statusExecution = "";
    public static String remarks = "";
    public static String screenshotPath;

    public static WebDriver openChrome(String chromedriverPath) {
        ChromeOptions options = new ChromeOptions();

        Map<String, Object> prefs = new HashMap<>();
        prefs.put("credentials_enable_service", false);
        prefs.put("profile.password_manager_enabled", false);
        prefs.put("profile.password_manager_leak_detection", false);

        options.addArguments("--incognito");
        options.setExperimentalOption("prefs", prefs);

        System.setProperty("webdriver.chrome.driver", chromedriverPath);
        WebDriver driver = new ChromeDriver(options);
        driver.manage().window().maximize();
        return driver;
    }

    public static void sendKeysByAttribute(WebDriver driver, String tagName, String attribute, String kondisi, String sendKeys) throws InterruptedException {
        String getAttribute = "";
        Boolean kondisisendKeysAttribute = false;
        while (kondisisendKeysAttribute == false) {
            List<WebElement> webElementList = driver.findElements(By.tagName(tagName));
            for (int i = 0; i < ((List<?>) webElementList).size(); i++) {
                try {
                    getAttribute = webElementList.get(i).getAttribute(attribute);
                    if (getAttribute.equalsIgnoreCase(kondisi)) {
                        webElementList.get(i).clear();
                        webElementList.get(i).sendKeys(sendKeys);
                        kondisisendKeysAttribute = true;
                        lib.statusExecution = "PASSED";
                        lib.remarks = "-";
                    }
                } catch (Exception e) {
                    System.out.println("masuk ke catch sendKeys attribute");
                    lib.statusExecution = "FAILED";
                    lib.remarks = "error sendkeysByAttribute";
                }
            }
        }
    }

    public static void clickByAttribute(WebDriver driver, String tagName, String attribute, String kondisi)
            throws InterruptedException {
        String getAttribute = "";
        Boolean kondisiClickByAttribute = false;
        while (kondisiClickByAttribute == false) {
            List<WebElement> webElementList = driver.findElements(By.tagName(tagName));
            for (int i = 0; i < webElementList.size(); i++) {
                try {
                    getAttribute = webElementList.get(i).getAttribute(attribute);
                    if (getAttribute.equalsIgnoreCase(kondisi)) {
                        webElementList.get(i).click();
                        kondisiClickByAttribute = true;
                        lib.statusExecution = "PASSED";
                        lib.remarks = "-";
                    }
                } catch (Exception e) {
                    System.out.println("masuk ke catch click by attribute");
                    lib.statusExecution = "FAILED";
                    lib.remarks = "error clickByAttribute";
                }
            }
        }
    }

    public static void saucedemoProductSearchByHref(WebDriver driver, String tagName, String product)
            throws InterruptedException {
        String getProductName = "";
        Boolean kondisiSPSBH = false;
        while (!kondisiSPSBH) {
            List<WebElement> webElementList = driver.findElements(By.tagName(tagName));
            for (int i = 0; i < webElementList.size(); i++) {
                try {
                    getProductName = webElementList.get(i).getText();
                    if (getProductName.equalsIgnoreCase(product)) {
                        webElementList.get(i).click();
                        kondisiSPSBH = true;
                        lib.statusExecution = "PASSED";
                        lib.remarks = "-";
                    }
                } catch (Exception e) {
                    System.out.println("masuk ke catch saucedemoProductSearchByHref");
                    lib.statusExecution = "FAILED";
                    lib.remarks = "error saucedemoProductSearchByHref";
                }
            }
        }
    }

    public static ArrayList<String> getDataSheet(String filePath, String fileName, String sheetName, Integer data) throws IOException {
        readExcelFile bacaExcel = new readExcelFile();
        Sheet sheet = bacaExcel.readExcel(filePath, fileName, sheetName);
        // read sheet CREATE
        Row row = sheet.getRow(data);
        Short lastCellCREATE = row.getLastCellNum();
        ArrayList<String> listDataSheet = new ArrayList<>();
        for (int i = 0; i < lastCellCREATE; i++) {
            Cell cell = row.getCell(i, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK);
            if (cell.getCellType() == CellType.NUMERIC){
                double numericValue = cell.getNumericCellValue();
                if (numericValue == Math.floor(numericValue)){
                    listDataSheet.add(String.valueOf((int) numericValue));
                } else {
                    listDataSheet.add(String.valueOf(numericValue));
                }
            } else if (cell.getCellType() == CellType.STRING){
                listDataSheet.add(cell.getStringCellValue());
            } else {
                listDataSheet.add("");
            }
        }
        return listDataSheet;
    }


}
