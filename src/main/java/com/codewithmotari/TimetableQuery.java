package com.codewithmotari;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.File;
import java.io.FileInputStream;
import java.util.*;

public class TimetableQuery {

    private static final String TIMETABLE_FILE = "src/main/resources/ici.xlsx";

    public static void main(String[] args) {
        Scanner scanner = new Scanner(System.in);
        System.out.print("Enter Class Code (e.g., BSIT/SEP2022/J-FT): ");
        String classCode = scanner.nextLine().trim();

        try {

            List<String[]> results = new ArrayList<>();


            FileInputStream fis = new FileInputStream(new File(TIMETABLE_FILE));
            Workbook workbook = new XSSFWorkbook(fis);
            Sheet sheet = workbook.getSheetAt(0);
            for(Row r:sheet){

                for(Cell c:r){
                    String cellValue = getCellValue(c);
                    if(cellValue.contains(classCode)){
                        String day=getCellValue(r.getCell(1));
                        String timeSlot=getCellValue(sheet.getRow(7).getCell(c.getColumnIndex()));
                        results.add(new String[]{day, timeSlot, cellValue});

                    }
                }
            }






            workbook.close();

            if (results.isEmpty()) {
                System.out.println("No timetable entries found for: " + classCode);
            } else {
                System.out.println("\nWeekly Timetable for " + classCode + ":");
                for (String[] entry : results) {
                    System.out.printf("%-25s | %-15s | %-50s%n", entry[0], entry[1], entry[2]);
                }
            }

        } catch (Exception e) {
            e.printStackTrace();
        }
    }

    private static String getCellValue(Cell cell) {
        if (cell == null) return "";
        if (cell.getCellType() == CellType.STRING) return cell.getStringCellValue().trim();
        if (cell.getCellType() == CellType.NUMERIC) return String.valueOf(cell.getNumericCellValue());
        return "";
    }
}
