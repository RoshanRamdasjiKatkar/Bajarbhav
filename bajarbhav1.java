
package Personal;

import org.apache.poi.ss.usermodel.*;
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
import java.util.ArrayList;
import java.util.Comparator;
import java.util.List;

public class Bajar1 {

    public static void main(String[] args) {

        // Commodities
        String[] commodities = {
                "हरभरा", "सोयाबिन", "मका", "तूर",
                "उडीद", "कांदा", "गहू", "ज्वारी", "मूग"
        };

        WebDriver driver = new ChromeDriver();

        driver.manage().timeouts()
                .implicitlyWait(Duration.ofSeconds(10));

        driver.manage().window().maximize();
        driver.manage().deleteAllCookies();

        try {

            driver.get("https://www.msamb.com/");

            // Select Marathi language
            WebElement language = driver.findElement(
                    By.xpath("//select[@id='language']"));

            Select s = new Select(language);
            s.selectByVisibleText("मराठी");

            // Open Bajar Bhav
            WebElement bajarbhav = driver.findElement(
                    By.xpath("//a[@title='आवक व बाजारभाव बाबत माहिती']"));

            JavascriptExecutor js =
                    (JavascriptExecutor) driver;

            js.executeScript(
                    "arguments[0].scrollIntoView();", bajarbhav);

            bajarbhav.click();

            // Current and previous dates
            LocalDate currentDate = LocalDate.now();
            LocalDate previousDate = currentDate.minusDays(1);

            DateTimeFormatter formatter =
                    DateTimeFormatter.ofPattern("dd/MM/yyyy");

            String todayDate = currentDate.format(formatter);
            String yesterdayDate = previousDate.format(formatter);

            System.out.println("Today's Date: " + todayDate);
            System.out.println("Yesterday's Date: " + yesterdayDate);

            // Create workbook
            XSSFWorkbook workbook = new XSSFWorkbook();

            // Excel headers
            String[] headers = {
                    "दिनांक",
                    "बाजार समिती",
                    "जात/प्रत",
                    "परिमाण",
                    "आवक",
                    "कमीत कमी दर",
                    "जास्तीत जास्त दर",
                    "सर्वसाधारण दर"
            };

            // Header style
            CellStyle yellowHeaderStyle =
                    workbook.createCellStyle();

            Font headerFont = workbook.createFont();
            headerFont.setFontName("Calibri");
            headerFont.setFontHeightInPoints((short) 12);
            headerFont.setBold(true);

            yellowHeaderStyle.setFont(headerFont);

            yellowHeaderStyle.setFillForegroundColor(
                    IndexedColors.YELLOW.getIndex());

            yellowHeaderStyle.setFillPattern(
                    FillPatternType.SOLID_FOREGROUND);

            yellowHeaderStyle.setBorderTop(BorderStyle.THIN);
            yellowHeaderStyle.setBorderBottom(BorderStyle.THIN);
            yellowHeaderStyle.setBorderLeft(BorderStyle.THIN);
            yellowHeaderStyle.setBorderRight(BorderStyle.THIN);

            // Normal cell style
            CellStyle normalStyle =
                    workbook.createCellStyle();

            Font normalFont = workbook.createFont();
            normalFont.setFontName("Calibri");
            normalFont.setFontHeightInPoints((short) 12);

            normalStyle.setFont(normalFont);

            normalStyle.setBorderTop(BorderStyle.THIN);
            normalStyle.setBorderBottom(BorderStyle.THIN);
            normalStyle.setBorderLeft(BorderStyle.THIN);
            normalStyle.setBorderRight(BorderStyle.THIN);

            // Loop through all commodities
            for (String commodity : commodities) {

                System.out.println(
                        "\nProcessing Commodity: " + commodity);

                // Select commodity
                WebElement commodityDrp =
                        driver.findElement(
                                By.xpath("//select[@id='drpCommodities']"));

                Select sDrp = new Select(commodityDrp);
                sDrp.selectByVisibleText(commodity);

                // Create Excel sheet
                XSSFSheet sheet =
                        workbook.createSheet(commodity);

                // Create header row (No title row)
                XSSFRow headerRow = sheet.createRow(0);

                headerRow.setHeightInPoints(25);

                for (int i = 0; i < headers.length; i++) {

                    Cell cell = headerRow.createCell(i);

                    cell.setCellValue(headers[i]);

                    cell.setCellStyle(yellowHeaderStyle);
                }

                // Get all website table rows
                List<WebElement> allRows =
                        driver.findElements(
                                By.xpath("//*[@id='tblCommodity']//tr"));

                // Store today's and yesterday's data
                List<String[]> dataList =
                        new ArrayList<>();

                String activeDate = "";

                // Read website table
                for (WebElement row : allRows) {

                    List<WebElement> columns =
                            row.findElements(By.tagName("td"));

                    String rowText = row.getText().trim();

                    // Detect date separator row
                    if (columns.size() == 1 &&
                            rowText.matches("\\d{2}/\\d{2}/\\d{4}")) {

                        if (rowText.equals(todayDate) ||
                                rowText.equals(yesterdayDate)) {

                            activeDate = rowText;

                        } else {

                            activeDate = "";
                        }

                        continue;
                    }

                    // Capture only today's and yesterday's records
                    if (activeDate.isEmpty() ||
                            columns.size() < 7) {

                        continue;
                    }

                    // Create record
                    String[] record = new String[8];

                    // First column: Date
                    record[0] = activeDate;

                    // Remaining seven columns
                    for (int i = 0; i < 7; i++) {

                        record[i + 1] =
                                columns.get(i).getText().trim();
                    }

                    dataList.add(record);
                }

                // Sort records:
                // 1. Today's data first
                // 2. Yesterday's data second
                // 3. Arrival highest to lowest within each date

                dataList.sort((a, b) -> {

                    int dateRankA =
                            a[0].equals(todayDate) ? 0 : 1;

                    int dateRankB =
                            b[0].equals(todayDate) ? 0 : 1;

                    // Sort date priority
                    int dateCompare =
                            Integer.compare(dateRankA, dateRankB);

                    if (dateCompare != 0) {
                        return dateCompare;
                    }

                    // Sort arrival descending
                    int arrivalA = Integer.parseInt(
                            a[4].replace(",", "").trim());

                    int arrivalB = Integer.parseInt(
                            b[4].replace(",", "").trim());

                    return Integer.compare(arrivalB, arrivalA);
                });

                // Write sorted data into Excel
                int rowIndex = 1;

                for (String[] record : dataList) {

                    XSSFRow excelRow =
                            sheet.createRow(rowIndex++);

                    for (int i = 0; i < record.length; i++) {

                        Cell cell =
                                excelRow.createCell(i);

                        // Arrival and price columns as numeric values
                        if (i >= 4 &&
                                record[i].matches("[0-9,]+")) {

                            cell.setCellValue(
                                    Double.parseDouble(
                                            record[i].replace(",", "")));

                        } else {

                            cell.setCellValue(record[i]);
                        }

                        cell.setCellStyle(normalStyle);
                    }
                }

                // Set column widths
                for (int i = 0; i < headers.length; i++) {

                    sheet.setColumnWidth(i, 4000);
                }

                System.out.println(
                        commodity + " - Total Records: "
                                + dataList.size());

                // Print date-wise record count
                long todayCount = dataList.stream()
                        .filter(r -> r[0].equals(todayDate))
                        .count();

                long yesterdayCount = dataList.stream()
                        .filter(r -> r[0].equals(yesterdayDate))
                        .count();

                System.out.println(
                        "Today's Records: " + todayCount);

                System.out.println(
                        "Yesterday's Records: " + yesterdayCount);
            }

            // Save Excel file
            try (FileOutputStream fileOut =
                         new FileOutputStream(
                                 new File("webtable_data.xlsx"))) {

                workbook.write(fileOut);

                System.out.println(
                        "\nExcel file created successfully!");

            } finally {

                workbook.close();
            }

        } catch (Exception e) {

            e.printStackTrace();

        } finally {

            // Close browser
            driver.quit();
        }
    }
}
