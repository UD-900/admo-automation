package org.example;

import org.openqa.selenium.OutputType;
import org.openqa.selenium.TakesScreenshot;
import org.openqa.selenium.WebDriver;

import java.io.File;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.StandardCopyOption;
import java.text.SimpleDateFormat;
import java.util.Date;

public class ScreenshotUtil {

    /**
     * Captures a screenshot and stores it under the given folder.
     * Returns the absolute file path of the saved image.
     */
    public static String takeScreenshot(WebDriver driver, String folder, String testName) throws IOException {
        File src = ((TakesScreenshot) driver).getScreenshotAs(OutputType.FILE);

        String timestamp = new SimpleDateFormat("yyyyMMdd_HHmmss").format(new Date());
        File dest = new File(folder + File.separator + testName + "_" + timestamp + ".png");

        dest.getParentFile().mkdirs(); // ensure folder exists
        Files.copy(src.toPath(), dest.toPath(), StandardCopyOption.REPLACE_EXISTING);

        return dest.getAbsolutePath();
    }
}
