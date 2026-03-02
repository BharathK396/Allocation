/*
package com.bench.service.Allocation.services;


import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.beans.factory.annotation.Value;
import org.springframework.boot.CommandLineRunner;
import org.springframework.stereotype.Component;

import java.io.*;
import java.util.HashMap;
import java.util.Map;

@Component
public class BenchAllocationStatus implements CommandLineRunner {

    private static final Logger logger =
            LoggerFactory.getLogger(BenchAllocationStatus.class);
    @Value("${bench.file1.path}")
    private String file1Path;

    @Value("${bench.file2.path}")
    private String file2Path;



    @Override
    public void run(String... args) throws Exception {

       // String file1Path = "C:/Users/vmandala/Downloads/Bench/file1.csv";
       // String file2Path = "C:/Users/vmandala/Downloads/Bench/file2.xlsx";

        Map<String, String> csvData = new HashMap<>();
        Map<String, String> updatedEmployees = new HashMap<>();
        Map<String, String> availableCsvEmployees = new HashMap<>();
        Map<String, String> notMatchedEmployees = new HashMap<>();

        logger.info("Starting Bench Allocation Job");
        logger.info("Starting Bench Allocation Job");
        logger.info("File1 Path: {}", file1Path);
        logger.info("File2 Path: {}", file2Path);
        // STEP 1: Read CSV
        try (BufferedReader br = new BufferedReader(new FileReader(file1Path))) {

            String line;
            boolean isHeader = true;

            while ((line = br.readLine()) != null) {

                if (isHeader) {
                    isHeader = false;
                    continue;
                }

                String[] columns = line.split(",");

                String employeeId = columns[0].trim();
                String allocationStatus = columns[15].trim();

                csvData.put(employeeId, allocationStatus);
                if ("AVAILABLE".equalsIgnoreCase(allocationStatus)) {
                    availableCsvEmployees.put(employeeId, allocationStatus);
                }
            }
        }

        // STEP 2: Read Excel & Update
        try (FileInputStream fis2 = new FileInputStream(file2Path);
             Workbook workbook = new XSSFWorkbook(fis2)) {

            Sheet sheet = workbook.getSheetAt(0);

            DataFormatter formatter = new DataFormatter();
// Track matched employees
            Map<String, Boolean> matchedEmployees = new HashMap<>();
            for (int i = 1; i <= sheet.getLastRowNum(); i++) {

                Row row = sheet.getRow(i);
                if (row == null) continue;

                String employeeId = formatter.formatCellValue(row.getCell(0)).trim();
                String excelStatus = formatter.formatCellValue(row.getCell(6)).trim();

                if (csvData.containsKey(employeeId)) {

                    String csvStatus = csvData.get(employeeId);

                    if (!csvStatus.equalsIgnoreCase(excelStatus)) {

                        row.getCell(6).setCellValue(csvStatus);
                        updatedEmployees.put(employeeId, csvStatus);
                    }
                    if ("AVAILABLE".equalsIgnoreCase(excelStatus)) {
                        matchedEmployees.put(employeeId, true);
                    }
                }


            }
// Find Missing / Not Updated
            for (String empId : availableCsvEmployees.keySet()) {

                if (!matchedEmployees.containsKey(empId)) {
                    notMatchedEmployees.put(empId, "AVAILABLE");
                }
            }
            try (FileOutputStream fos = new FileOutputStream(file2Path)) {
                workbook.write(fos);
            }
        }

        // STEP 3: Logging
        logger.info("Updated Employee Details");

        updatedEmployees.forEach((empId, status) ->
                logger.info("Employee ID: {} | Allocation Status: {}", empId, status)
        );

        logger.info("Total Updated Count: {}", updatedEmployees.size());
        logger.info("Bench Allocation Job Completed");

        // STEP 4: Log Results
        logger.info("Employees AVAILABLE in CSV but Missing/Not Updated in Excel:");

        notMatchedEmployees.forEach((empId, status) ->
                logger.info("Employee ID: {} | Allocation Status: {}", empId, status)
        );

        logger.info("Total Count: {}", notMatchedEmployees.size());
        logger.info("Bench Allocation Job Completed");
    }
}
*/
