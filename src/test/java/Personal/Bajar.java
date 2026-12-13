package Personal;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.JavascriptExecutor;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.support.ui.Select;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.time.Duration;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.util.*;

public class Bajar {

    public static void main(String[] args) {

        String[] commodities = {
                "हरभरा",
                "सोयाबिन",
                "मका",
                "तूर",
                "उडीद",
                "कांदा",
                "गहू",
                "ज्वारी",
                "मूग",
                "कापूस"
        };

        WebDriver driver = new ChromeDriver();

        try {

            driver.manage().timeouts().implicitlyWait(Duration.ofSeconds(10));
            driver.manage().window().maximize();
            driver.manage().deleteAllCookies();

            driver.get("https://www.msamb.com/");

            WebElement language = driver.findElement(By.id("language"));
            Select languageSelect = new Select(language);
            languageSelect.selectByVisibleText("मराठी");

            WebElement bajarbhav = driver.findElement(
                    By.xpath("//a[@title='आवक व बाजारभाव बाबत माहिती']")
            );

            JavascriptExecutor js = (JavascriptExecutor) driver;
            js.executeScript("arguments[0].scrollIntoView();", bajarbhav);
            bajarbhav.click();

            File excelFile = new File("webtable_data.xlsx");

            XSSFWorkbook workbook;

            if (excelFile.exists()) {
                FileInputStream fis = new FileInputStream(excelFile);
                workbook = new XSSFWorkbook(fis);
                fis.close();
            } else {
                workbook = new XSSFWorkbook();
            }

            // Header Style
            CellStyle headerStyle = workbook.createCellStyle();

            Font headerFont = workbook.createFont();
            headerFont.setBold(true);
            headerFont.setFontHeightInPoints((short) 12);

            headerStyle.setFont(headerFont);
            headerStyle.setFillForegroundColor(
                    IndexedColors.YELLOW.getIndex());
            headerStyle.setFillPattern(
                    FillPatternType.SOLID_FOREGROUND);

            headerStyle.setBorderTop(BorderStyle.THIN);
            headerStyle.setBorderBottom(BorderStyle.THIN);
            headerStyle.setBorderLeft(BorderStyle.THIN);
            headerStyle.setBorderRight(BorderStyle.THIN);

            // Data Style
            CellStyle normalStyle = workbook.createCellStyle();

            normalStyle.setBorderTop(BorderStyle.THIN);
            normalStyle.setBorderBottom(BorderStyle.THIN);
            normalStyle.setBorderLeft(BorderStyle.THIN);
            normalStyle.setBorderRight(BorderStyle.THIN);

            String currentDate =
                    LocalDate.now()
                            .format(DateTimeFormatter.ofPattern("dd-MM-yyyy"));

            for (String commodity : commodities) {

                System.out.println("Processing : " + commodity);

                WebElement commodityDrp =
                        driver.findElement(By.id("drpCommodities"));

                Select commoditySelect =
                        new Select(commodityDrp);

                commoditySelect.selectByVisibleText(commodity);

                Thread.sleep(3000);

                LocalDate previousDate =
                        LocalDate.now().minusDays(1);

                String formattedPreviousDate =
                        previousDate.format(
                                DateTimeFormatter.ofPattern("dd/MM/yyyy"));

                List<WebElement> rows =
                        driver.findElements(
                                By.xpath(
                                        "//*[@id='tblCommodity']//tr//td[contains(text(),'"
                                                + formattedPreviousDate
                                                + "')]/ancestor::tr/preceding-sibling::tr"
                                ));

                XSSFSheet sheet =
                        workbook.getSheet(commodity);

                if (sheet == null) {
                    sheet = workbook.createSheet(commodity);
                }

                // Create Header
                if (sheet.getPhysicalNumberOfRows() == 0) {

                    Row headerRow =
                            sheet.createRow(0);

                    String[] headers = {
                            "Date",
                            "बाजार समिती",
                            "जात/प्रत",
                            "परिमाण",
                            "आवक",
                            "कमीत कमी दर",
                            "जास्तीत जास्त दर",
                            "सर्वसाधारण दर"
                    };

                    for (int i = 0;
                         i < headers.length;
                         i++) {

                        Cell cell =
                                headerRow.createCell(i);

                        cell.setCellValue(headers[i]);
                        cell.setCellStyle(headerStyle);

                        sheet.setColumnWidth(i, 7000);
                    }
                }

                // Existing records
                Set<String> existingRecords =
                        new HashSet<>();

                for (int r = 1;
                     r <= sheet.getLastRowNum();
                     r++) {

                    Row row = sheet.getRow(r);

                    if (row == null)
                        continue;

                    Cell dateCell =
                            row.getCell(0);

                    Cell marketCell =
                            row.getCell(1);

                    if (dateCell != null &&
                            marketCell != null) {

                        String key =
                                dateCell.toString().trim()
                                        + "_"
                                        + marketCell.toString().trim();

                        existingRecords.add(key);
                    }
                }

                int nextRowNum =
                        sheet.getLastRowNum() + 1;

                for (int rowIndex = 2;
                     rowIndex < rows.size();
                     rowIndex++) {

                    WebElement webRow =
                            rows.get(rowIndex);

                    List<WebElement> columns =
                            webRow.findElements(By.tagName("td"));

                    if (columns.isEmpty()) {
                        continue;
                    }

                    String marketCommittee =
                            columns.get(0)
                                    .getText()
                                    .trim();

                    String uniqueKey =
                            currentDate + "_"
                                    + marketCommittee;

                    if (existingRecords.contains(uniqueKey)) {
                        continue;
                    }

                    Row excelRow =
                            sheet.createRow(nextRowNum++);

                    Cell dateCell =
                            excelRow.createCell(0);

                    dateCell.setCellValue(currentDate);
                    dateCell.setCellStyle(normalStyle);

                    for (int col = 0;
                         col < columns.size();
                         col++) {

                        Cell excelCell =
                                excelRow.createCell(col + 1);

                        excelCell.setCellValue(
                                columns.get(col).getText());

                        excelCell.setCellStyle(normalStyle);
                    }

                    existingRecords.add(uniqueKey);
                }

                // Sort by Date and Arrival
                sortSheetByDateAndArrival(sheet);

                System.out.println(
                        commodity +
                                " data updated and sorted successfully.");
            }

            FileOutputStream fos =
                    new FileOutputStream(excelFile);

            workbook.write(fos);

            fos.close();
            workbook.close();

            System.out.println(
                    "Excel updated successfully without duplicates.");

        } catch (Exception e) {

            e.printStackTrace();

        } finally {

            driver.quit();
        }
    }

    private static void sortSheetByDateAndArrival(XSSFSheet sheet) {

        if (sheet.getLastRowNum() <= 1) {
            return;
        }

        DateTimeFormatter formatter =
                DateTimeFormatter.ofPattern("dd-MM-yyyy");

        Map<LocalDate, List<String[]>> groupedData =
                new TreeMap<>(Comparator.reverseOrder());

        for (int i = 1;
             i <= sheet.getLastRowNum();
             i++) {

            Row row =
                    sheet.getRow(i);

            if (row == null) {
                continue;
            }

            String[] values =
                    new String[8];

            for (int j = 0;
                 j < 8;
                 j++) {

                Cell cell =
                        row.getCell(j);

                values[j] =
                        cell == null
                                ? ""
                                : cell.toString().trim();
            }

            try {

                LocalDate date =
                        LocalDate.parse(
                                values[0],
                                formatter);

                groupedData
                        .computeIfAbsent(
                                date,
                                k -> new ArrayList<>())
                        .add(values);

            } catch (Exception ignored) {
            }
        }

        // Delete old rows
        for (int i = sheet.getLastRowNum();
             i >= 1;
             i--) {

            Row row =
                    sheet.getRow(i);

            if (row != null) {
                sheet.removeRow(row);
            }
        }

        int rowNum = 1;

        // Latest Date First
        // Highest Arrival First
        for (Map.Entry<LocalDate,
                List<String[]>> entry
                : groupedData.entrySet()) {

            List<String[]> rows =
                    entry.getValue();

            rows.sort((r1, r2) -> {

                double arrival1 =
                        parseArrival(r1[4]);

                double arrival2 =
                        parseArrival(r2[4]);

                return Double.compare(
                        arrival2,
                        arrival1);
            });

            for (String[] rowData : rows) {

                Row newRow =
                        sheet.createRow(rowNum++);

                for (int col = 0;
                     col < rowData.length;
                     col++) {

                    newRow.createCell(col)
                            .setCellValue(
                                    rowData[col]);
                }
            }
        }
    }

    private static double parseArrival(String value) {

        try {

            return Double.parseDouble(
                    value.replace(",", "")
                            .trim());

        } catch (Exception e) {

            return 0;
        }
    }
}