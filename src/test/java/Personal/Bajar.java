package Personal;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.*;
import org.openqa.selenium.By;
import org.openqa.selenium.JavascriptExecutor;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.support.ui.Select;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.time.Duration;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.util.List;

public class Bajar {
    public static void main(String[] args) {
        // Define the commodities you want to loop through
        String[] commodities = {"हरभरा","सोयाबिन", "मका", "तूर", "उडीद", "कांदा", "गहू", "ज्वारी", "मूग"};
//        

        WebDriver driver = new ChromeDriver();
        driver.manage().timeouts().implicitlyWait(Duration.ofSeconds(10));
        driver.manage().window().maximize();
        driver.manage().deleteAllCookies();
        driver.get("https://www.msamb.com/");

        WebElement language = driver.findElement(By.xpath("//select[@id='language']"));
        Select s = new Select(language);
        s.selectByVisibleText("मराठी");

        WebElement bajarbhav = driver.findElement(By.xpath("//a[@title='आवक व बाजारभाव बाबत माहिती']"));
        JavascriptExecutor js = (JavascriptExecutor) driver;
        js.executeScript("arguments[0].scrollIntoView();", bajarbhav);
        bajarbhav.click();

        // Create a new workbook for Excel
        XSSFWorkbook workbook = new XSSFWorkbook();

        // Loop through the commodities to create individual sheets
        for (String commodity : commodities) {
            WebElement commodityDrp = driver.findElement(By.xpath("//select[@id='drpCommodities']"));
            Select sDrp = new Select(commodityDrp);
            sDrp.selectByVisibleText(commodity);

            LocalDate currentDate = LocalDate.now();
            LocalDate previousDate = currentDate.minusDays(1);
            DateTimeFormatter formatter = DateTimeFormatter.ofPattern("dd/MM/yyyy");
            String formattedPreviousDate = previousDate.format(formatter);

            // Get all rows of the table for the selected commodity
            List<WebElement> rows = driver.findElements(By.xpath("//*[@id=\"tblCommodity\"]//tr//td[contains(text(), '"
                    + formattedPreviousDate + "')]/ancestor::tr/preceding-sibling::tr"));

            // Create a new sheet for each commodity
            XSSFSheet sheet = workbook.createSheet(commodity);

            // Styles
            CellStyle boldGreenStyle = workbook.createCellStyle();
            Font boldFont = workbook.createFont();
            boldFont.setFontName("Calibri");
            boldFont.setFontHeightInPoints((short) 12);
            boldFont.setBold(true);
            boldGreenStyle.setFont(boldFont);
            boldGreenStyle.setAlignment(HorizontalAlignment.CENTER);
            boldGreenStyle.setVerticalAlignment(VerticalAlignment.CENTER);
            boldGreenStyle.setFillForegroundColor(IndexedColors.LIGHT_GREEN.getIndex());
            boldGreenStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
            boldGreenStyle.setBorderTop(BorderStyle.THIN);
            boldGreenStyle.setBorderBottom(BorderStyle.THIN);
            boldGreenStyle.setBorderLeft(BorderStyle.THIN);
            boldGreenStyle.setBorderRight(BorderStyle.THIN);

            CellStyle yellowHeaderStyle = workbook.createCellStyle();
            Font headerFont = workbook.createFont();
            headerFont.setFontName("Calibri");
            headerFont.setFontHeightInPoints((short) 12);
            headerFont.setBold(true);
            yellowHeaderStyle.setFont(headerFont);
            yellowHeaderStyle.setFillForegroundColor(IndexedColors.YELLOW.getIndex());
            yellowHeaderStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
            yellowHeaderStyle.setBorderTop(BorderStyle.THIN);
            yellowHeaderStyle.setBorderBottom(BorderStyle.THIN);
            yellowHeaderStyle.setBorderLeft(BorderStyle.THIN);
            yellowHeaderStyle.setBorderRight(BorderStyle.THIN);

            CellStyle normalStyle = workbook.createCellStyle();
            Font normalFont = workbook.createFont();
            normalFont.setFontName("Calibri");
            normalFont.setFontHeightInPoints((short) 12);
            normalStyle.setFont(normalFont);
            normalStyle.setBorderTop(BorderStyle.THIN);
            normalStyle.setBorderBottom(BorderStyle.THIN);
            normalStyle.setBorderLeft(BorderStyle.THIN);
            normalStyle.setBorderRight(BorderStyle.THIN);

            // Merge the first row cells
            sheet.addMergedRegion(new CellRangeAddress(0, 0, 0, 6));
            XSSFRow row0 = sheet.createRow(0);
            row0.setHeightInPoints(25);
            Cell headerCell = row0.createCell(0);
            DateTimeFormatter formatter1 = DateTimeFormatter.ofPattern("dd-MM-yyyy"); // Adjusted date format
            String formattedDate = currentDate.format(formatter1);
            headerCell.setCellValue(formattedDate + " आजचे " + commodity + " बाजारभाव");
            headerCell.setCellStyle(boldGreenStyle);

            // Create the header row
            XSSFRow row1 = sheet.createRow(1);
            row1.setHeightInPoints(20);
            String[] headers = {"बाजार समिती", "जात/प्रत", "परिमाण", "आवक", "कमीत कमी दर", "जास्तीत जास्त दर", "सर्वसाधारण दर"};
            for (int i = 0; i < headers.length; i++) {
                Cell cell = row1.createCell(i);
                cell.setCellValue(headers[i]);
                cell.setCellStyle(yellowHeaderStyle);
            }

            // Populate table rows
            for (int rowIndex = 2; rowIndex < rows.size(); rowIndex++) {
                WebElement row = rows.get(rowIndex);
                List<WebElement> columns = row.findElements(By.tagName("td"));

                XSSFRow excelRow = sheet.createRow(rowIndex);
                for (int columnIndex = 0; columnIndex < columns.size(); columnIndex++) {
                    WebElement cell = columns.get(columnIndex);
                    String cellData = cell.getText();

                    Cell excelCell = excelRow.createCell(columnIndex);
                    excelCell.setCellValue(cellData);
                    excelCell.setCellStyle(normalStyle);
                }
            }

            // Adjust column widths for mobile readability
            for (int i = 0; i < headers.length; i++) {
                sheet.setColumnWidth(i, 4000); // Set a fixed width for all columns
            }
        }

        // Write the data to an Excel file
        try (FileOutputStream fileOut = new FileOutputStream(new File("webtable_data.xlsx"))) {
            workbook.write(fileOut);
            System.out.println("Excel file created successfully!");
        } catch (IOException e) {
            e.printStackTrace();
        }
     

        // Close the browser
        driver.quit();
    }
}
