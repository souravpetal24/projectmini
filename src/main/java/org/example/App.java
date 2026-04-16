package org.example;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.JavascriptExecutor;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.WebDriverWait;

import java.io.ByteArrayOutputStream;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.time.Duration;
import java.util.ArrayList;
import java.util.List;

public class App {


    static final int firstN=0;
    static final int lastN=1;
    static final int Mob=2;
    static final int pass=3;
    static final int Day=4;
    static final int Mon=5;
    static final int Year=6;
    static final int Gender=7;
    static final int Expected=8;
    static final int Actual=9;
    static final int Status=10;


    static final String Excel_path = "C:\\Users\\2479371\\IdeaProjects\\projectmini\\re\\ExcelUtils.xlsx";

    public static List<String[]> readExcelData(String filePath) throws Exception {


        List<String[]> data = new ArrayList<>();

        FileInputStream fis = new FileInputStream(Excel_path);
        Workbook workbook = new XSSFWorkbook(fis);
        Sheet sheet = workbook.getSheetAt(0);

        int lastRow = sheet.getLastRowNum();

        // skip header (row 0)
        for (int i = 1; i <= lastRow; i++) {

            Row row = sheet.getRow(i);
            if (row == null) continue;

            int totalCells = row.getLastCellNum();
            String[] rowData = new String[totalCells];

            for (int j = 0; j < totalCells; j++) {
                Cell cell = row.getCell(j);

                rowData[j] = getCellValue(cell);
            }

            data.add(rowData);
        }

        workbook.close();
        fis.close();

        return data;
    }

    private static String getCellValue(Cell cell) {

        if (cell == null) return "";

        if (cell.getCellType() == CellType.STRING)
            return cell.getStringCellValue();

        if (cell.getCellType() == CellType.NUMERIC)
            return String.valueOf((long) cell.getNumericCellValue());

        if (cell.getCellType() == CellType.BOOLEAN)
            return String.valueOf(cell.getBooleanCellValue());

        return "";
    }

    public static void writeResult(
            String path,
            int rowIndex,
            String actual,
            String status
    ) throws Exception {

        FileInputStream fis = new FileInputStream(path);
        Workbook workbook = new XSSFWorkbook(fis);
        Sheet sheet = workbook.getSheetAt(0);

        // +1 because header row exists
        Row row = sheet.getRow(rowIndex + 1);
        if (row == null)
            row = sheet.createRow(rowIndex + 1);


        Cell actualCell = row.createCell(Actual);
        actualCell.setCellValue(actual);

        Cell statusCell = row.createCell(Status);
        statusCell.setCellValue(status);

        fis.close();

        FileOutputStream fos = new FileOutputStream(path);
        workbook.write(fos);

        fos.close();
        workbook.close();

    }


    public static void runTest(WebDriver driver, WebDriverWait wait,
                               JavascriptExecutor js, String[] row) throws InterruptedException {

        String firstName = row[firstN];
        String lastName  = row[lastN];
        String mobile    = row[Mob];
        String day       = row[Day];
        String month     = row[Mon];
        String year      = row[Year];
        String gender    = row[Gender];

        //Navigate to Facebook
        driver.get("https://www.fb.com");

        // Open "Create New Account"
        wait.until(ExpectedConditions.elementToBeClickable(
                By.xpath("//*[@id=\"login_form\"]/div/div[1]/div/div[5]/div/a/div"))).click();

        // First Name
        wait.until(ExpectedConditions.visibilityOfElementLocated(
                By.xpath("//*[@id=\"_R_1cl2p4jikacppb6amH1_\"]"))).sendKeys(firstName);

        //  Last Name
        driver.findElement(By.xpath("//*[@id=\"_R_1kl2p4jikacppb6amH1_\"]")).sendKeys(lastName);

        //  Mobile
        WebElement mobileField = driver.findElement(
                By.xpath("//*[@id=\"_R_6ad8p4jikacppb6amH1_\"]"));
        mobileField.clear();
        mobileField.sendKeys(mobile);

        //  Day
        try {
            driver.findElement(By.id("_r_3_")).click();
            driver.findElement(By.xpath("//div[normalize-space()='" + day + "']")).click();
        } catch (Exception ignored) {}

        //Month
        try {
            wait.until(ExpectedConditions.elementToBeClickable(By.id("_r_9_"))).click();
            driver.findElement(By.xpath("//div[contains(text(),'" + month + "')]")).click();
        } catch (Exception ignored) {}

        //Year
        try {
            wait.until(ExpectedConditions.elementToBeClickable(By.id("_r_f_"))).click();
            driver.findElement(By.xpath("//div[contains(text(),'" + year + "')]")).click();
        } catch (Exception ignored) {}

        // Gender
        wait.until(ExpectedConditions.elementToBeClickable(
                By.id("_R_mad6p4jikacppb6amH2_"))).click();
        driver.findElement(By.xpath("//div[contains(text(),'" + gender + "')]")).click();

        //  Click Password field (just to trigger validation)
        wait.until(ExpectedConditions.elementToBeClickable(
                By.id("_R_clap4jikacppb6amH1_"))).click();

        //  Submit Sign Up
        WebElement signUpBtn = wait.until(ExpectedConditions.elementToBeClickable(
                By.xpath("//div[@class='x1ja2u2z x78zum5 x2lah0s x1n2onr6 xl56j7k " +
                        "x6s0dn4 xozqiw3 x1q0g3np x972fbf x10w94by x1qhh985 x14e42zd " +
                        "x9f619 xtvsq51 xqbgfmv xbe3n85 x7a1id4 x1d9i5bo x1xila8y " +
                        "x1bumbmr xc8cyl1']")));
        js.executeScript("arguments[0].scrollIntoView(true);", signUpBtn);
        js.executeScript("arguments[0].click();", signUpBtn);

        //  Capture error messages
        StringBuilder actualErrors = new StringBuilder();

        try {
            WebElement mobileError = wait.until(ExpectedConditions.visibilityOfElementLocated(
                    By.xpath("//*[@id=\"_R_6ad8p4jikacppb6am_\"]/div/div[2]/span")));
            actualErrors.append(mobileError.getText());
        } catch (Exception e) {
            actualErrors.append("");
        }
        System.out.println("\n");
        try {
            WebElement passwordError = wait.until(ExpectedConditions.visibilityOfElementLocated(
                    By.xpath("//*[@id=\"_R_clap4jikacppb6am_\"]/div/div[2]/span")));
            actualErrors.append(passwordError.getText());
        } catch (Exception e) {
            actualErrors.append("");
        }

        row[Actual] = actualErrors.toString();
    }

    public static void main(String[] args) throws Exception {

        List<String[]> testData = readExcelData(Excel_path);
        System.out.println("Total test cases found: " + testData.size());

        WebDriver driver = new ChromeDriver();
        driver.manage().window().maximize();
        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
        JavascriptExecutor js = (JavascriptExecutor) driver;

        for (int i = 0; i < testData.size(); i++) {
            String[] row = testData.get(i);
            System.out.println("\n--- Running Test Case " + (i + 1) + " ---");
            System.out.println("Name   : " + row[firstN] + " " + row[lastN]);
            System.out.println("Mobile : " + row[Mob]);

            try {
                runTest(driver, wait, js, row);

                String expected = row[Expected];
                String actual   = row[Actual];

                // Compare expected vs actual (trim + normalize whitespace)
                String status = expected.trim().equalsIgnoreCase(actual.trim()) ? "PASS" : "FAIL";

                System.out.println("Actual : " + actual);
                System.out.println("Status : " + status);

                writeResult(Excel_path, i, actual, status);

            } catch (Exception e) {
                System.out.println("Error  : " + e.getMessage());
                writeResult(Excel_path, i, "Exception: " + e.getMessage(), "Error");
            }
        }

        System.out.println("\nAll test cases completed. Closing browser...");
        driver.quit();
        System.out.println("Results written back to: " + Excel_path);
    }
}