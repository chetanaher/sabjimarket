package org.example;

import com.fasterxml.jackson.databind.ObjectMapper;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.jsoup.Jsoup;
import org.jsoup.nodes.Document;
import org.jsoup.nodes.Element;
import org.jsoup.select.Elements;
import org.springframework.boot.SpringApplication;
import org.springframework.boot.autoconfigure.SpringBootApplication;
import org.springframework.scheduling.annotation.EnableScheduling;
import org.springframework.scheduling.annotation.Scheduled;

import java.io.FileOutputStream;
import java.io.IOException;
import java.time.LocalDate;
import java.util.*;

//TIP To <b>Run</b> code, press <shortcut actionId="Run"/> or
// click the <icon src="AllIcons.Actions.Execute"/> icon in the gutter.
@SpringBootApplication
@EnableScheduling
public class Main {
    private static final String APMC_URL = "https://apmcpune.in/bajarbhav/view-daily-bajarbhav/main-leafy-veg/2026-01-25"; // Example URL

    public static void main(String[] args) {
        SpringApplication.run(Main.class, args);
    }

    @Scheduled(cron = "0 */1 * * * ?")
   // @Scheduled(cron = "0 0 16 * * ?")
    public void fetchDailyPrices() throws Exception {
        List<Map<String, Object>> commodities = new ArrayList<>();

        String[] urls = {
                "https://apmcpune.in/bajarbhav/view-daily-bajarbhav/main-fruit",
                "https://apmcpune.in/bajarbhav/view-daily-bajarbhav/main-gul-bhusar-dhanya",
                "https://apmcpune.in/bajarbhav/view-daily-bajarbhav/ful",
                "https://apmcpune.in/bajarbhav/view-daily-bajarbhav/keli-paan",
                "https://apmcpune.in/bajarbhav/view-daily-bajarbhav/main-chinese",
                "https://apmcpune.in/bajarbhav/view-daily-bajarbhav/main-leafy-veg",
                "https://apmcpune.in/bajarbhav/view-daily-bajarbhav/main-kanda",
                "https://apmcpune.in/bajarbhav/view-daily-bajarbhav/main-gul-bhusar-dry-fruits",
                "https://apmcpune.in/bajarbhav/view-daily-bajarbhav/main-veg"
        };

        for (String url : urls) {
            Document doc = Jsoup.connect(url + "/" + LocalDate.now()).get();
            Elements rows = doc.select("table tr");

            for (Element row : rows) {
                Elements cols = row.select("td");
                if (cols.size() >= 6) {
                    Map<String, Object> commodity = new HashMap<>();
                    commodity.put("name", cols.get(0).text());
                    commodity.put("akaka", cols.get(1).text());
                    commodity.put("awak", cols.get(2).text());
                    commodity.put("min_price", cols.get(3).text());
                    commodity.put("max_price", cols.get(4).text());
                    commodity.put("avg_price", cols.get(5).text());
                    commodities.add(commodity);
                }
            }
        }

        // Convert to JSON (optional)
        Map<String, Object> jsonOutput = new HashMap<>();
        jsonOutput.put("date", LocalDate.now().toString());
        jsonOutput.put("market", "APMC Pune");
        jsonOutput.put("categories", commodities);

        ObjectMapper mapper = new ObjectMapper();
        String json = mapper.writerWithDefaultPrettyPrinter().writeValueAsString(jsonOutput);
        System.out.println(json);



        // Save to Excel
        saveToExcel(commodities);
       // You can save this to DB or file
    }
    public void saveToExcel(List<Map<String, Object>> commodities) throws Exception {
        Workbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("APMC Prices");

        // Header
        Row header = sheet.createRow(0);
        String[] columns = {"Name", "Akaka", "Awak", "Min Price", "Max Price", "Avg Price"};
        for (int i = 0; i < columns.length; i++) {
            header.createCell(i).setCellValue(columns[i]);
        }

        // Data
        int rowNum = 1;
        for (Map<String, Object> commodity : commodities) {
            Row row = sheet.createRow(rowNum++);
            row.createCell(0).setCellValue((String) commodity.get("name"));
            row.createCell(1).setCellValue((String) commodity.get("akaka"));
            row.createCell(2).setCellValue((String) commodity.get("awak"));
            row.createCell(3).setCellValue((String) commodity.get("min_price"));
            row.createCell(4).setCellValue((String) commodity.get("max_price"));
            row.createCell(5).setCellValue((String) commodity.get("avg_price"));
        }

        // Save at specific location

        String filePath = "F:/Chetan/ideas/SolaleleBhajiOnline/apmc_prices_" + LocalDate.now() + ".xlsx";
        try (FileOutputStream fileOut = new FileOutputStream(filePath)) {
            workbook.write(fileOut);
            System.out.println("Excel file created at: " + filePath);
        }
        workbook.close();
    }
}