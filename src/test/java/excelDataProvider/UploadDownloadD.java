package excelDataProvider;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.time.Duration;
import java.util.ArrayList;
import java.util.Iterator;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.WebDriverWait;
import org.testng.Assert;

public class UploadDownloadD {

    public static void main(String[] args) throws IOException {

        String fruitName = "Apple";
        String updatedValue = "603";
        String fileName = "C:\\Users\\vahid.tyagi-ns\\Downloads\\download.xlsx";

        WebDriver driver = new ChromeDriver();
        driver.manage().timeouts().implicitlyWait(Duration.ofSeconds(7));
        driver.get("https://rahulshettyacademy.com/upload-download-test/index.html");

        // Download
        driver.findElement(By.cssSelector("#downloadButton")).click();

        // Edit Excel → get column → get row → update cell
        int col = getColumnNumber(fileName, "price");
        int row = getRowNumber(fileName, "Apple");
        Assert.assertTrue(updateCell(fileName, row, col, updatedValue));

        // Upload
        WebElement upload = driver.findElement(By.cssSelector("input[type='file']"));
        upload.sendKeys(fileName);

        // Wait for success toast
        By toastLocator = By.cssSelector(".Toastify__toast-body div:nth-child(2)");
        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));

        wait.until(ExpectedConditions.visibilityOfElementLocated(toastLocator));
        String toastText = driver.findElement(toastLocator).getText();
        System.out.println(toastText);

        Assert.assertEquals(toastText, "Updated Excel Data Successfully.");

        wait.until(ExpectedConditions.invisibilityOfElementLocated(toastLocator));

        // Verify updated Excel data in table
        String priceColumn = driver.findElement(By.xpath("//div[text()='Price']")).getAttribute("data-column-id");
        String actualPrice = driver.findElement(By.xpath(
                "//div[text()='" + fruitName + "']/parent::div/parent::div/div[@id='cell-" + priceColumn + "-undefined']")
        ).getText();

        System.out.println(actualPrice);
        Assert.assertEquals(updatedValue, actualPrice);
    }


    // ================================
    // UPDATE EXCEL CELL
    // ================================
    private static boolean updateCell(String fileName, int row, int col, String updatedValue) throws IOException {

        FileInputStream fis = new FileInputStream(fileName);
        XSSFWorkbook workbook = new XSSFWorkbook(fis);
        XSSFSheet sheet = workbook.getSheet("Sheet1");

        Row rowField = sheet.getRow(row - 1);
        Cell cellField = rowField.getCell(col - 1);

        cellField.setCellValue(updatedValue);

        FileOutputStream fos = new FileOutputStream(fileName);
        workbook.write(fos);

        workbook.close();
        fis.close();

        return true;
    }


    // ================================
    // GET ROW NUMBER
    // ================================
    private static int getRowNumber(String fileName, String text) throws IOException {

        FileInputStream fis = new FileInputStream(fileName);
        XSSFWorkbook workbook = new XSSFWorkbook(fis);
        XSSFSheet sheet = workbook.getSheet("Sheet1");

        Iterator<Row> rows = sheet.iterator();
        int rowIndex = -1;
        int k = 1;

        while (rows.hasNext()) {

            Row row = rows.next();
            Iterator<Cell> cells = row.cellIterator();

            while (cells.hasNext()) {

                Cell cell = cells.next();

                if (cell.getCellType() == CellType.STRING &&
                        cell.getStringCellValue().equalsIgnoreCase(text)) {

                    rowIndex = k;
                }
            }

            k++;
        }

        workbook.close();
        return rowIndex;
    }


    // ================================
    // GET COLUMN NUMBER
    // ================================
    private static int getColumnNumber(String fileName, String colName) throws IOException {

        FileInputStream fis = new FileInputStream(fileName);
        XSSFWorkbook workbook = new XSSFWorkbook(fis);
        XSSFSheet sheet = workbook.getSheet("Sheet1");

        Iterator<Row> rows = sheet.iterator();
        Row firstRow = rows.next();

        Iterator<Cell> ce = firstRow.cellIterator();
        int k = 1;
        int column = 0;

        while (ce.hasNext()) {

            Cell value = ce.next();

            if (value.getStringCellValue().equalsIgnoreCase(colName)) {
                column = k;
            }
            k++;
        }

        workbook.close();
        return column;
    }
}
