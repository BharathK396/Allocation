package com.bench.service.Allocation.services;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.beans.factory.annotation.Value;
import org.springframework.boot.CommandLineRunner;
import org.springframework.stereotype.Component;

import java.io.BufferedReader;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.FileReader;
import java.util.HashMap;
import java.util.Map;




import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.beans.factory.annotation.Value;
import org.springframework.boot.CommandLineRunner;
import org.springframework.stereotype.Component;

import java.io.BufferedReader;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.FileReader;
import java.util.HashMap;
import java.util.Map;

public class AllocationTest {

        private static final Logger logger =
                LoggerFactory.getLogger(com.bench.service.Allocation.services.BenchAllocationStatusService.class);



        public static void main(String... args) throws Exception {

       String file1Path = "C:/Users/vmandala/Downloads/Bench/lst1/file1.csv";
        String file2Path = "C:/Users/vmandala/Downloads/Bench/lst1/file2.xlsx";

            logger.info("Starting Bench Allocation Job");
            logger.info("Starting Bench Allocation Job");
            logger.info("File1 Path: {}", file1Path);
            logger.info("File2 Path: {}", file2Path);

            Map<String, String> csvData = new HashMap<>();
            Map<String, String> updatedEmployees = new HashMap<>();
            Map<String, String> availableCsvEmployees = new HashMap<>();
            Map<String, String> notMatchedEmployees = new HashMap<>();

            logger.info("Starting Bench Allocation Job");

            // STEP 1: Read CSV
            Map<String, Integer> csvHeaderIndex = new HashMap<>();
            Map<String, String> csvAllocationData = new HashMap<>();
            Map<String, String> csvSkillsData = new HashMap<>();
            try (BufferedReader br = new BufferedReader(new FileReader(file1Path))) {

                String headerLine = br.readLine();
                String[] headers = headerLine.split(",");

                for (int i = 0; i < headers.length; i++) {
                    csvHeaderIndex.put(headers[i].trim().toUpperCase(), i);
                }

                String line;
                while ((line = br.readLine()) != null) {

                  //  String[] columns = line.split(",");
                    String[] columns = line.split(",(?=(?:[^\"]*\"[^\"]*\")*[^\"]*$)", -1);
                    String employeeId = columns[csvHeaderIndex.get("EMP ID")].trim();
                    String allocationStatus = columns[csvHeaderIndex.get("ALLOCATION STATUS")].trim();
                    //    String employeeSkills = columns[csvHeaderIndex.get("EMPLOYEE SKILLS")].trim();


                    csvAllocationData.put(employeeId, allocationStatus);
                    //   csvSkillsData.put(employeeId, employeeSkills);
                    if ("AVAILABLE".equalsIgnoreCase(allocationStatus)) {
                        availableCsvEmployees.put(employeeId, allocationStatus);
                    }
                }
            }

            // STEP 2: Read Excel & Update
            try (FileInputStream fis2 = new FileInputStream(file2Path);
                 Workbook workbook = new XSSFWorkbook(fis2)) {

                Sheet sheet = workbook.getSheetAt(0);

                // Read header row
                Row headerRow = sheet.getRow(0);
                Map<String, Integer> excelHeaderIndex = new HashMap<>();

                for (Cell cell : headerRow) {
                    excelHeaderIndex.put(
                            cell.getStringCellValue().trim().toUpperCase(),
                            cell.getColumnIndex()
                    );
                }

                //   Sheet sheet = workbook.getSheetAt(0);

                DataFormatter formatter = new DataFormatter();

                int empIdCol = excelHeaderIndex.get("EMP ID");
                int allocationCol = excelHeaderIndex.get("ALLOCATION STATUS");
                //  int primarySkillCol = excelHeaderIndex.get("Primary skill");
                // Track matched employees
                Map<String, Boolean> matchedEmployees = new HashMap<>();
                for (int i = 1; i <= sheet.getLastRowNum(); i++) {

                    Row row = sheet.getRow(i);
                    if (row == null) continue;

                    String employeeId = formatter.formatCellValue(row.getCell(empIdCol)).trim();
                    String excelStatus = formatter.formatCellValue(row.getCell(allocationCol)).trim();
                    //    String primarySkill = formatter.formatCellValue(row.getCell(primarySkillCol)).trim();

                    // Allocation update
                    if (csvAllocationData.containsKey(employeeId)) {

                        String csvStatus = csvAllocationData.get(employeeId);

                        if (!csvStatus.equalsIgnoreCase(excelStatus)) {
                            row.getCell(allocationCol).setCellValue(csvStatus);
                            updatedEmployees.put(employeeId, csvStatus);
                        }
                        if ("AVAILABLE".equalsIgnoreCase(excelStatus)) {
                            matchedEmployees.put(employeeId, true);
                        }
                    }

                    // Primary Skill update (only if empty)
               /* if ((primarySkill == null || primarySkill.isBlank())
                        && csvSkillsData.containsKey(employeeId)) {

                    String skillFromCsv = csvSkillsData.get(employeeId);

                    Cell skillCell = row.getCell(primarySkillCol);
                    if (skillCell == null) {
                        skillCell = row.createCell(primarySkillCol);
                    }

                    skillCell.setCellValue(skillFromCsv);

                    logger.info("Updated Primary Skill for Employee ID: {} -> {}",
                            employeeId, skillFromCsv);
                }*/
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

            // STEP 4: Log Results
            logger.info("Employees AVAILABLE in CSV but Missing/Not Updated in Excel:");

            notMatchedEmployees.forEach((empId, status) ->
                    logger.info("Employee ID: {} | Allocation Status: {}", empId, status)
            );

            logger.info("Total Updated Count: {}", updatedEmployees.size());
            logger.info("Bench Allocation Job Completed");
        }
    }


