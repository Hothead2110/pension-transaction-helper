package com.example.bernadette.controllers;

import jakarta.servlet.http.HttpServletResponse;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

import java.time.LocalDate;
import java.time.ZoneId;
import java.time.format.DateTimeFormatter;
import java.io.OutputStream;
import java.util.*;

@RestController
@RequestMapping("/pension")
public class EducationController {

    static class PersonInfo {
        String name;
        String payrollRef;
    }

    DateTimeFormatter dateFormatter =
            DateTimeFormatter.ofPattern("dd-MM-yyyy");

    DataFormatter formatter = new DataFormatter();

    @PostMapping("/education")
    public void uploadExcel(
            @RequestParam("inputFile") MultipartFile inputFile,
            @RequestParam("mappingFile") MultipartFile mappingFile,
            HttpServletResponse response) {

        try {
            // Load claimant details from the mapping workbook.
            // Claim Reference -> PersonInfo(Name, PayrollRef)
            Map<String, PersonInfo> mapping = new HashMap<>();

            Workbook mapWorkbook = WorkbookFactory.create(mappingFile.getInputStream());
            Sheet mapSheet = mapWorkbook.getSheetAt(0);

            for (Row row : mapSheet) {
                if (row.getRowNum() == 0) continue;

                String claimRef = formatter.formatCellValue(row.getCell(0))
                        .trim()
                        .split("\\s+")[0];

                String name = formatter.formatCellValue(row.getCell(1)).trim();

                String payrollRef = formatter.formatCellValue(row.getCell(2)).trim();

                PersonInfo p = new PersonInfo();
                p.name = name;
                p.payrollRef = payrollRef;

                mapping.put(claimRef, p);
            }

            // Store payment amounts by person and payment date.
            // PersonKey (Name|PayrollRefernce) -> (Date -> Amount)
            Map<String, Map<LocalDate, Double>> personData = new HashMap<>();
            Set<LocalDate> allDates = new TreeSet<>();

            Workbook inputWorkbook = WorkbookFactory.create(inputFile.getInputStream());
            Sheet sheet = inputWorkbook.getSheetAt(0);

            for (Row row : sheet) {

                if (row.getCell(8) == null) {
                    continue;
                }

                Cell dateCell = row.getCell(4);

                LocalDate date = dateCell.getDateCellValue()
                        .toInstant()
                        .atZone(ZoneId.systemDefault())
                        .toLocalDate();

                String claimRef = row.getCell(6).toString().trim().split("\\s+")[0];

                if (claimRef.isEmpty()) {
                    continue;
                }

                double amount = 0.0;
                Cell amountCell = row.getCell(8);

                if (amountCell != null) {
                    if (amountCell.getCellType() == CellType.NUMERIC) {
                        amount = amountCell.getNumericCellValue();
                    } else {
                        try {
                            amount = Double.parseDouble(amountCell.toString().replace(",", ""));
                        } catch (Exception ignored) {}
                    }
                }

                PersonInfo person = null;

                // Match records using the first 7 characters of the claim reference.
                // Transaction references may contain additional suffixes that are not present
                // in the mapping workbook.
                String claimRefShort = claimRef.length() >=10 ? claimRef.substring(0, 10) : claimRef;

                for (String mapKey : mapping.keySet()) {

                    String mapKeyShort = mapKey.length() >= 10 ? mapKey.substring(0, 10) : mapKey;

                    if (mapKeyShort.equals(claimRefShort)) {
                        person = mapping.get(mapKey);
                        break;
                    }
                }

                if (person == null) {
                    continue;
                }

                String personKey = person.name + "|" + person.payrollRef;

                personData.putIfAbsent(personKey, new HashMap<>());

                personData.get(personKey)
                        .merge(date, amount, Double::sum);

                allDates.add(date);
            }

            mapWorkbook.close();
            inputWorkbook.close();

            // Create the output workbook containing one row per person.
            Workbook outputWorkbook = new XSSFWorkbook();
            Sheet outputSheet = outputWorkbook.createSheet("Processed");

            // Create static columns followed by a dynamic column for each payment date.
            Row header = outputSheet.createRow(0);
            header.createCell(0).setCellValue("Name");
            header.createCell(1).setCellValue("Payroll Reference");

            int col = 2;

            for (LocalDate date : allDates) {
                header.createCell(col++).setCellValue(date.format(dateFormatter));
            }

            // Populate one row per person and place amounts in the appropriate date column.
            int rowNum = 1;

            for (String personKey : personData.keySet()) {
                String[] parts = personKey.split("\\|");

                Row row = outputSheet.createRow(rowNum++);

                row.createCell(0).setCellValue(parts[0]);
                row.createCell(1).setCellValue(parts[1]);

                Map<LocalDate, Double> dateMap = personData.get(personKey);

                int colIndex = 2;
                for (LocalDate date : allDates) {
                    Double val = dateMap.get(date);

                    if (val != null) {
                        row.createCell(colIndex).setCellValue(val);
                    }

                    colIndex++;
                }
            }

            // Auto-size columns
            for (int i = 0; i < col; i++) {
                outputSheet.autoSizeColumn(i);
            }

            // Return the generated workbook to the browser.
            response.setContentType(
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            );

            response.setHeader(
                    "Content-Disposition",
                    "attachment; filename=processed.xlsx"
            );

            OutputStream out = response.getOutputStream();
            outputWorkbook.write(out);
            outputWorkbook.close();
            out.close();

        } catch (Exception e) {
            e.printStackTrace();
        }
    }
}